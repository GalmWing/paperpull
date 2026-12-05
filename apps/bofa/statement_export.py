"""Bank of America statement text helpers and combined-statement export."""
from __future__ import annotations

import json
import os
import re
from datetime import date
from pathlib import Path
from typing import Iterator

from paperpull_core import shared_folder

_ACCOUNT_NUMBER = re.compile(r"Account number:\s*([0-9](?:[ -]*[0-9]){11})", re.I)
_BALANCE = re.compile(r"(beginning|ending) balance on (.+) (\S+)", re.I)
_DEPOSITS = "deposits and other additions"
_GROUPS = r"deposits and other additions|atm and debit card subtractions|other subtractions|checks|service fees"
_SUBTOTAL = re.compile(rf"({_GROUPS})\s+(\S+)", re.I)
_TABLE = re.compile(rf"({_GROUPS})(?:\s*(?:[-\u2013\u2014]\s*)?(continued))?", re.I)
_COLUMNS = re.compile(r"date\s+(?:transaction\s+)?description\s+amount", re.I)
_ENTRY = re.compile(r"(\d{1,2}/\d{1,2}(?:/\d{2,4})?)\s+(.+)\s+(\S+)")
CACHE_VERSION = 3


def is_combined_statement_heading(line: str) -> bool:
    return line.strip().casefold() == "your combined statement"


def statement_account_numbers(header: list[str]) -> list[str]:
    return [re.sub(r"\D", "", match[1]) for line in header if (match := _ACCOUNT_NUMBER.fullmatch(line))]


def filed_rows(index: Path, rows: list[dict]) -> Iterator[tuple[dict, bool, str]]:
    """Yield ``(index_row, is_combined, problem)`` for export candidates.

    The index retains superseded copies, so use download history when
    available to identify the current file. A nonempty problem tells the
    exporter to show the statement as unverified without parsing it.
    """
    problem = ""
    try:
        progress = json.loads(shared_folder.read_text(index.parent / "progress.json", "utf-8-sig"))
        if not isinstance(progress, dict):
            raise ValueError("not a document map")
    except FileNotFoundError:
        progress = {}
    except (OSError, ValueError):
        progress = {}
        problem = "the current download history could not be read"

    def key(raw: str) -> Path:
        return Path(os.path.normcase(os.path.abspath(index.parent / raw.strip())))

    current = {
        key(rec["pdf_path"]): rec for rec in progress.values()
        if isinstance(rec, dict) and not rec.get("combined_with")
        and (rec.get("state") in ("Completed", "PDF Verified")
             or (not rec.get("state") and rec.get("downloaded_ok") is True))
        and isinstance(rec.get("pdf_path"), str) and rec["pdf_path"].strip()
    }
    review, seen = key("Manual Review"), set()
    for row in rows:
        raw = (row.get("PDF Full Path") or "").strip()
        if not raw or Path(raw).suffix.lower() != ".pdf":
            continue
        path = key(raw)
        status = (row.get("Processing Status") or "").strip().casefold()
        category = (row.get("Category") or "").strip().casefold()
        if (status not in ("", "completed", "pdf verified") or category not in ("", "statement")
                or path.is_relative_to(review) or path in seen or (progress and path not in current)):
            continue
        seen.add(path)
        yield {**row, "PDF Full Path": raw}, bool(current.get(path, {}).get("combined_digest")), problem


def _cents(token, parse_amount):
    value = 0.0 if token in ("0", "$0") else parse_amount(token)
    return round(value * 100) if value is not None else None


def _summary(lines, parse_date, parse_amount):
    opening = None
    expected = {}
    for line in lines:
        if balance := _BALANCE.fullmatch(line):
            day = parse_date(balance[2])
            value = _cents(balance[3], parse_amount)
            if day is None or value is None:
                return None
            mark = date.fromisoformat(day), value
            if opening is None and balance[1].casefold() == "beginning":
                opening = mark
            elif opening is not None and balance[1].casefold() == "ending" and _DEPOSITS in expected:
                return opening, mark, expected
            else:
                return None
        elif opening is not None:
            subtotal = _SUBTOTAL.fullmatch(line)
            if not subtotal:
                return None
            name, value = subtotal[1].casefold(), _cents(subtotal[2], parse_amount)
            if value is None or name in expected:
                return None
            expected[name] = value
    return None


def _activity(lines, end: date, parse_date, parse_amount):
    transactions, totals = [], {}
    group = None
    columns = invalid = False
    for line in lines:
        if table := _TABLE.fullmatch(line):
            name = table[1].casefold()
            # A continuation must match the open category and repeat its
            # column headings before we accept more rows.
            invalid |= group != name if table[2] else group is not None
            group, columns = name, False
        elif group and _COLUMNS.fullmatch(line):
            columns = True
        elif group and line.casefold().startswith("total " + group + " "):
            group, columns = None, False
        elif columns and (entry := _ENTRY.fullmatch(line)):
            # A waived fee can print its original charge in the description.
            # The rightmost Amount column is what was actually posted.
            value = _cents(entry[3], parse_amount)
            day = parse_date(entry[1], end.year, (end.month, end.day))
            if day is None or value is None:
                invalid = True
                continue
            date.fromisoformat(day)
            transactions.append({"date": day, "description": entry[2], "amount": value / 100, "balance": None})
            totals[group] = totals.get(group, 0) + value
    return transactions, totals, invalid or group is not None


def _unverified(reason: str) -> dict:
    return {"transactions": [], "sum": 0.0, "status": "could not verify, " + reason}


def parse_lines(lines: list[str], doc_date: str | None, combined: bool, *,
                parse_statement, parse_date, parse_amount, dates_outside_period) -> list[dict]:
    """Return one export result per account in a combined statement.

    Use the default parser for standalone statements. Report a known
    combined statement as unverified when its cover heading is missing.
    """
    if not lines:
        return [_unverified("the PDF has no readable text")]
    lines = [line.strip() for line in lines]
    covers = [i for i, line in enumerate(lines) if is_combined_statement_heading(line)]
    if not covers:
        if combined:
            return [_unverified("the combined statement's cover could not be read")]
        return [parse_statement(lines, doc_date)]

    # A running "Account #" header can name a different account. Only pair
    # full account-number lines with a nearby Account summary heading.
    headers = [(i, numbers[0][-4:]) for i, line in enumerate(lines)
               if (numbers := statement_account_numbers([line]))]
    summaries = [i for i, line in enumerate(lines) if line.casefold() == "account summary"]
    if len(headers) < 2:
        return [_unverified("not all account sections could be identified")]
    stops = [i for i, _ in headers[1:]] + [len(lines)]
    boundaries = list(zip(headers, summaries, stops))
    if (len(covers) != 1 or len(headers) != len(summaries) or len({tail for _, tail in headers}) != len(headers)
            or any(not covers[0] < header < summary < min(stop, header + 10)
                   for (header, _), summary, stop in boundaries)):
        return [_unverified("the account boundaries were unclear")]

    results = []
    for (_, tail), summary, stop in boundaries:
        account = f"Account (...{tail})"
        section = lines[summary + 1:stop]
        found = _summary(section, parse_date, parse_amount)
        if found is None:
            results.append(dict(_unverified("the account summary could not be read"), account=account))
            continue
        (start, opening), (end, closing), expected = found
        transactions, totals, invalid = _activity(section, end, parse_date, parse_amount)
        period_start, period_end = start.isoformat(), end.isoformat()
        # A matching net can hide offsetting errors, so check the printed
        # credit, debit and category totals as well as the closing balance.
        net = sum(totals.values())
        credits = sum(round(t["amount"] * 100) for t in transactions if t["amount"] > 0)
        debits = sum(round(t["amount"] * 100) for t in transactions if t["amount"] < 0)
        if invalid or start > end or dates_outside_period(transactions, period_start, period_end):
            status = "could not verify, some activity or dates could not be read"
        elif (opening + net != closing or credits != expected[_DEPOSITS]
              or debits != sum(v for k, v in expected.items() if k != _DEPOSITS)
              or any(totals.get(k, 0) != expected.get(k, 0) for k in totals.keys() | expected.keys())):
            status = "not reconciled, activity differs from the account summary"
        else:
            status = "reconciled, account summary and activity"
        results.append({"account": account, "period_start": period_start, "period_end": period_end,
                        "beginning": opening / 100, "ending": closing / 100, "sum": net / 100,
                        "transactions": transactions, "status": status})
    return results

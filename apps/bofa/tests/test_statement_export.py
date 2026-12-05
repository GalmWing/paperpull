"""Bank of America statement layouts and their rows in the mixed workbook."""
import csv
import importlib.util
from pathlib import Path

import pytest

TOOL = Path(__file__).resolve().parents[3] / "tools" / "export_transactions.py"
spec = importlib.util.spec_from_file_location("test_transaction_exporter", TOOL)
assert spec is not None and spec.loader is not None
exporter = importlib.util.module_from_spec(spec)
spec.loader.exec_module(exporter)

PROVIDER = "Example Combined Bank"
PAGES = [
    "Your combined statement\nfor June 1, 2026 to June 30, 2026",
    """Account number: 0000 0000 1111
Your Checking
Account summary
Beginning balance on June 1, 2026 $100.00
Deposits and other additions 40.00
Other subtractions -20.00
Service fees 0.00
Ending balance on June 30, 2026 $120.00
Deposits and other additions
Date Description Amount
06/04 Payroll 40.00
Total deposits and other additions 40.00
Other subtractions
Date Description Amount
06/07 Transfer to savings -20.00
Total other subtractions -20.00
Service fees
Date Transaction description Amount
06/30 Monthly fee of $12.00 waived 0.00
Total service fees 0.00""",
    """Account number: 0000 0000 2222
Your Savings
Account summary
Beginning balance on June 1, 2026 $200.00
Deposits and other additions 20.25
Ending balance on June 30, 2026 $220.25
Deposits and other additions
Date Description Amount
06/07 Transfer from checking memo $5.00 20.00""",
    """Your Checking | Account # 0000 0000 1111
Deposits and other additions - continued
Date Description Amount
06/30 Interest earned 0.25
Total deposits and other additions 20.25""",
]


def _index(root, provider, files):
    root.mkdir(exist_ok=True)
    with (root / f"{provider} Document Index.csv").open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.writer(file)
        writer.writerow(["PDF Full Path", "Document Date"])
        writer.writerows((path, "2026-06-30") for path in files)


def _workbook_rows(path):
    openpyxl = pytest.importorskip("openpyxl")
    workbook = openpyxl.load_workbook(path, read_only=True)
    try:
        out = {}
        for sheet in ("Statements", "Transactions"):
            lines = workbook[sheet].values
            fields = next(lines)
            out[sheet] = [dict(zip(fields, line)) for line in lines]
        return out
    finally:
        workbook.close()


def test_all_contains_both_banks_and_reads_the_filed_pdf_once(tmp_path, monkeypatch):
    pytest.importorskip("pdfplumber")
    pytest.importorskip("openpyxl")
    bank = tmp_path / "Bank statements"
    moved = tmp_path / "Moved documents" / "Combined.pdf"
    other = tmp_path / "Other statements" / "Other.pdf"
    for path in (moved, other):
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(b"%PDF")
    _index(bank, PROVIDER, [moved])
    _index(other.parent, "Example Bank", [other])
    reads = []
    standalone = """Statement Period: 06/01/2026 to 06/30/2026
Beginning Balance $100.00
06/04 Deposit 40.00
Ending Balance $140.00"""

    def pages(path, *, chars_when):
        reads.append(path)
        return [{"text": page} for page in {other: [standalone], moved: PAGES}[path]]

    monkeypatch.setattr(exporter.pdf_reader, "plumbed", pages)
    baseline = _workbook_rows(exporter.export(tmp_path, provider="Example Bank")["path"])
    result = exporter.export(tmp_path)
    assert (result["statements"], result["transactions"], result["reconciled"]) == (3, 6, 3)
    assert (result["read"], result["cached"], reads) == (1, 1, [other, moved])
    workbook = _workbook_rows(result["path"])
    for sheet in workbook:
        assert [row for row in workbook[sheet] if row["Provider"] == "Example Bank"] == baseline[sheet]
    statements = [row for row in workbook["Statements"] if row["Provider"] == PROVIDER]
    assert [(r["Account"], r["Statement"], r["Ending Balance"]) for r in statements] == [
        ("Account (...1111)", "Combined.pdf", 120), ("Account (...2222)", "Combined.pdf", 220.25),
    ]
    assert {r["Description"]: (r["Account"], r["Amount"]) for r in workbook["Transactions"]
            if r["Provider"] == PROVIDER} == {
        "Payroll": ("Account (...1111)", 40),
        "Transfer to savings": ("Account (...1111)", -20),
        "Monthly fee of $12.00 waived": ("Account (...1111)", 0),
        "Transfer from checking memo $5.00": ("Account (...2222)", 20),
        "Interest earned": ("Account (...2222)", 0.25),
    }
    again = exporter.export(tmp_path, as_csv=True)
    assert (again["transactions"], again["read"], again["cached"], reads) == (6, 0, 2, [other, moved])
    assert not (bank / exporter.CACHE_NAME).exists()
    with open(again["path"], encoding="utf-8-sig", newline="") as file:
        assert sum(row["Provider"] == PROVIDER for row in csv.DictReader(file)) == 5


@pytest.mark.parametrize("layout", ["no page breaks", "ambiguous", "overlapping markers"])
def test_export_checks_account_boundaries(tmp_path, monkeypatch, layout):
    pytest.importorskip("pdfplumber")
    pytest.importorskip("openpyxl")
    bank = tmp_path / "Bank statements"
    _index(bank, PROVIDER, ["combined.pdf"])
    (bank / "combined.pdf").write_bytes(b"%PDF")
    pages = list(PAGES)
    if layout == "no page breaks":
        pages = ["\n".join(PAGES)]
        statuses, transactions = ["reconciled", "reconciled"], 5
    elif layout == "ambiguous":
        pages[2] = pages[2].replace("Account number: 0000 0000 2222\n", "")
        statuses, transactions = ["could not verify"], 0
    else:
        pages[2] = pages[2].replace("Account number: 0000 0000 2222\n", "")
        pages[1] = pages[1].replace("Account summary\n", "Account number: 0000 0000 2222\nAccount summary\n")
        statuses, transactions = ["could not verify"], 0
    monkeypatch.setattr(exporter.pdf_reader, "plumbed", lambda *a, **k: [{"text": p} for p in pages])

    result = exporter.export(tmp_path)
    statements = _workbook_rows(result["path"])["Statements"]
    assert result["transactions"] == transactions
    assert [row["Status"].split(",")[0] for row in statements] == statuses
    assert all(row["Provider"] == PROVIDER for row in statements)

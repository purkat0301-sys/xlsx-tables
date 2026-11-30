from pathlib import Path
from xlsx_tables.scan import scan

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert scan(EX / "clean.xlsx") == []


def test_tables():
    findings = scan(EX / "tables.xlsx")
    assert len(findings) == 1
    t = findings[0]
    assert t.sheet == "Orders"
    assert t.name == "OrderLines"
    assert t.ref == "A1:C5"
    assert t.header_rows == 1
    assert t.totals_rows == 1
    assert t.columns == ("SKU", "Qty", "Amount")

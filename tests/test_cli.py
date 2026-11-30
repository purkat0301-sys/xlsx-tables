import json
from pathlib import Path
from xlsx_tables.cli import main

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert main([str(EX / "clean.xlsx")]) == 0


def test_tables(capsys):
    assert main([str(EX / "tables.xlsx"), "--format", "json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data["tables"] == 1
    assert data["findings"][0]["columns"] == ["SKU", "Qty", "Amount"]


def test_missing():
    assert main(["/no/file.xlsx"]) == 2

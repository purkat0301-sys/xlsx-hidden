import json
from pathlib import Path
from xlsx_hidden.cli import main

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert main([str(EX / "clean.xlsx")]) == 0


def test_messy(capsys):
    assert main([str(EX / "messy.xlsx"), "--format", "json"]) == 1
    data = json.loads(capsys.readouterr().out)
    assert data["summary"]["findings"] >= 5
    kinds = {f["kind"] for f in data["findings"]}
    assert {"sheet", "row", "column", "name"} <= kinds


def test_missing():
    assert main(["/no/file.xlsx"]) == 2

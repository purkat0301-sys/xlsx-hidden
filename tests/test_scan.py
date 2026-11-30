from pathlib import Path
from xlsx_hidden.scan import scan, summary

EX = Path(__file__).resolve().parents[1] / "examples"


def kinds(findings):
    return {(f.kind, f.level) for f in findings}


def test_clean():
    findings = scan(EX / "clean.xlsx")
    assert findings == []
    assert summary(findings)["findings"] == 0


def test_messy():
    findings = scan(EX / "messy.xlsx")
    k = kinds(findings)
    assert ("sheet", "hidden") in k
    assert ("sheet", "veryHidden") in k
    assert ("row", "hidden") in k
    assert ("row", "filter-hidden") in k
    assert ("column", "hidden") in k
    assert ("name", "hidden") in k
    sheets = {f.sheet for f in findings if f.kind == "sheet"}
    assert "HiddenBudget" in sheets
    assert "Notes" in sheets


def test_ignore_filter():
    all_ = scan(EX / "messy.xlsx")
    skipped = scan(EX / "messy.xlsx", ignore_filter=True)
    assert any(f.level == "filter-hidden" for f in all_)
    assert all(f.level != "filter-hidden" for f in skipped)
    assert len(skipped) < len(all_)

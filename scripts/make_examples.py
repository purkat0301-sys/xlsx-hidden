#!/usr/bin/env python3
"""Write the example workbooks under examples/."""
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "tests"))
from xlsx_builder import build

EX = Path(__file__).resolve().parents[1] / "examples"
build(EX / "clean.xlsx", hidden_row=None, hidden_col=None, hidden_sheet=False, very_hidden_sheet=False, hidden_name=False)
build(
    EX / "messy.xlsx",
    hidden_sheet=True,
    very_hidden_sheet=True,
    hidden_row=5,
    hidden_col=3,
    hidden_name=True,
    autofilter=True,
    filter_hidden_row=3,
)
print("wrote", EX / "clean.xlsx", "and", EX / "messy.xlsx")

"""Command line for xlsx-hidden."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .scan import scan, summary


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(
        prog="xlsx-hidden",
        description="List hidden and very hidden sheets, rows, columns and defined names in an .xlsx.",
    )
    p.add_argument("--version", action="version", version=f"xlsx-hidden {__version__}")
    p.add_argument("file")
    p.add_argument("--ignore-filter", action="store_true", help="do not report rows hidden only by an AutoFilter")
    p.add_argument("--format", choices=("text", "json"), default="text")
    a = p.parse_args(argv)
    try:
        findings = scan(Path(a.file), ignore_filter=a.ignore_filter)
    except (OSError, ValueError) as e:
        print(f"error: {e}", file=sys.stderr)
        return 2
    s = summary(findings)
    if a.format == "json":
        json.dump({"summary": s, "findings": [f.__dict__ for f in findings]}, sys.stdout, indent=2)
        sys.stdout.write("\n")
    else:
        print(
            f"{s['findings']} hidden item(s): "
            f"{s['sheets']} sheet(s), {s['rows']} row(s), {s['columns']} column(s), {s['names']} name(s)"
            + (f" (including {s['filter_hidden_rows']} filter-hidden row(s))" if s["filter_hidden_rows"] else "")
        )
        for f in findings:
            print(f"  {f.line()}")
    return 1 if findings else 0

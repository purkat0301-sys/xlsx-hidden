"""Find hidden and very hidden sheets, rows, columns and defined names in an xlsx."""
from __future__ import annotations

import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _is_true(val: str | None) -> bool:
    return (val or "").strip().lower() in {"1", "true"}


def _col_letters(n: int) -> str:
    """1-based column index to Excel letters."""
    letters = []
    while n:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters)) or "A"


@dataclass(frozen=True)
class Finding:
    kind: str  # sheet, row, column, name
    level: str  # hidden, veryHidden, filter-hidden
    sheet: str
    ref: str
    detail: str

    def line(self) -> str:
        where = f"{self.sheet} {self.ref}".strip()
        return f"{self.kind}: {self.level}: {where}: {self.detail}"


def _sheet_targets(zf: zipfile.ZipFile) -> dict[str, str]:
    """Map workbook relationship id -> worksheet path inside the zip."""
    try:
        data = zf.read("xl/_rels/workbook.xml.rels")
    except KeyError:
        return {}
    root = ET.fromstring(data)
    out: dict[str, str] = {}
    for rel in root:
        if _local(rel.tag) != "Relationship":
            continue
        rid = rel.attrib.get("Id") or rel.attrib.get("id") or ""
        target = rel.attrib.get("Target") or ""
        typ = rel.attrib.get("Type") or ""
        if "worksheet" not in typ and not target.startswith("worksheets/"):
            continue
        if target.startswith("/"):
            path = target.lstrip("/")
        else:
            path = "xl/" + target.lstrip("./")
        out[rid] = path
    return out


def scan(path: Path, *, ignore_filter: bool = False) -> list[Finding]:
    path = Path(path)
    if not zipfile.is_zipfile(path):
        raise ValueError(f"{path}: not a zip/xlsx file")
    with zipfile.ZipFile(path) as zf:
        names = set(zf.namelist())
        if "EncryptedPackage" in names or "encryption.xml" in names:
            raise ValueError(f"{path}: encrypted workbooks are refused")
        if "xl/workbook.xml" not in names:
            raise ValueError(f"{path}: no xl/workbook.xml")
        findings: list[Finding] = []
        rels = _sheet_targets(zf)
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets: list[tuple[str, str, str]] = []  # name, state, path
        for el in wb.iter():
            if _local(el.tag) == "sheet":
                name = el.attrib.get("name") or ""
                state = el.attrib.get("state") or "visible"
                rid = el.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id") or el.attrib.get("id") or ""
                target = rels.get(rid, "")
                sheets.append((name, state, target))
                if state.lower() in {"hidden", "veryhidden"}:
                    level = "veryHidden" if state.lower() == "veryhidden" else "hidden"
                    findings.append(Finding("sheet", level, name, "", f"workbook sheet state is {level}"))
            if _local(el.tag) == "definedName":
                hidden = _is_true(el.attrib.get("hidden"))
                if hidden:
                    nm = el.attrib.get("name") or ""
                    text = (el.text or "").strip()
                    findings.append(Finding("name", "hidden", "", nm, text or "hidden defined name"))
        for name, _state, target in sheets:
            if not target or target not in names:
                continue
            root = ET.fromstring(zf.read(target))
            filter_ref = ""
            for el in root.iter():
                if _local(el.tag) == "autoFilter":
                    filter_ref = el.attrib.get("ref") or ""
                    break
            filter_rows = _rows_in_ref(filter_ref) if filter_ref else set()
            for el in root.iter():
                loc = _local(el.tag)
                if loc == "col" and (_is_true(el.attrib.get("hidden")) or el.attrib.get("width") == "0"):
                    start = int(el.attrib.get("min") or "1")
                    end = int(el.attrib.get("max") or start)
                    if start == end:
                        ref = _col_letters(start)
                        detail = f"column {ref} is hidden"
                    else:
                        ref = f"{_col_letters(start)}:{_col_letters(end)}"
                        detail = f"columns {ref} are hidden"
                    findings.append(Finding("column", "hidden", name, ref, detail))
                if loc == "row" and _is_true(el.attrib.get("hidden")):
                    r = el.attrib.get("r") or ""
                    level = "filter-hidden" if r.isdigit() and int(r) in filter_rows else "hidden"
                    if level == "filter-hidden" and ignore_filter:
                        continue
                    detail = (
                        f"row {r} is hidden by a filter ({filter_ref})"
                        if level == "filter-hidden"
                        else f"row {r} is hidden"
                    )
                    findings.append(Finding("row", level, name, r, detail))
        return findings


def _rows_in_ref(ref: str) -> set[int]:
    """Row numbers covered by a simple A1:C10-style ref (used to tag filter-hidden rows)."""
    if not ref or ":" not in ref:
        return set()
    left, right = ref.split(":", 1)

    def row_of(cell: str) -> int | None:
        digits = "".join(ch for ch in cell if ch.isdigit())
        return int(digits) if digits else None

    a, b = row_of(left), row_of(right)
    if a is None or b is None:
        return set()
    lo, hi = min(a, b), max(a, b)
    return set(range(lo, hi + 1))


def summary(findings: list[Finding]) -> dict:
    def count(kind: str) -> int:
        return sum(1 for f in findings if f.kind == kind)

    return {
        "findings": len(findings),
        "sheets": count("sheet"),
        "rows": count("row"),
        "columns": count("column"),
        "names": count("name"),
        "filter_hidden_rows": sum(1 for f in findings if f.level == "filter-hidden"),
    }

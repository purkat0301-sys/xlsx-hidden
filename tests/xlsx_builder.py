"""Build a minimal xlsx zip with hidden sheets, rows, columns and names."""
from __future__ import annotations

import zipfile
from pathlib import Path

CT = """<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  {overrides}
</Types>
"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
"""

WB = """<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    {sheets}
  </sheets>
  {names}
</workbook>
"""

WB_RELS = """<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {rels}
</Relationships>
"""

SHEET = """<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  {cols}
  {auto}
  <sheetData>
    {rows}
  </sheetData>
</worksheet>
"""


def _row(n: int, text: str, hidden: bool = False) -> str:
    hid = ' hidden="1"' if hidden else ""
    return f'<row r="{n}"{hid}><c r="A{n}" t="inlineStr"><is><t>{text}</t></is></c></row>'


def build(
    dest: Path,
    *,
    hidden_sheet: bool = False,
    very_hidden_sheet: bool = False,
    hidden_row: int | None = 5,
    hidden_col: int | None = 3,
    hidden_name: bool = False,
    autofilter: bool = False,
    filter_hidden_row: int | None = None,
) -> Path:
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    sheet_meta = [("Visible", "visible")]
    if hidden_sheet:
        sheet_meta.append(("HiddenBudget", "hidden"))
    if very_hidden_sheet:
        sheet_meta.append(("Notes", "veryHidden"))

    overrides = []
    sheet_tags = []
    rels = []
    parts: dict[str, str] = {
        "_rels/.rels": ROOT_RELS,
    }
    for i, (name, state) in enumerate(sheet_meta, start=1):
        rid = f"rId{i}"
        state_attr = "" if state == "visible" else f' state="{state}"'
        sheet_tags.append(f'<sheet name="{name}" sheetId="{i}" r:id="{rid}"{state_attr}/>')
        rels.append(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        )
        overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
        cols = ""
        auto = ""
        if i == 1 and hidden_col:
            cols = f'<cols><col min="{hidden_col}" max="{hidden_col}" hidden="1" width="0"/></cols>'
        if i == 1 and autofilter:
            # Keep the filter range away from hidden_row so that row is not tagged filter-hidden.
            auto = '<autoFilter ref="A1:A4"/>'
        rows = [_row(1, "header")]
        for n in range(2, 7):
            hide = False
            if i == 1:
                if hidden_row is not None and n == hidden_row:
                    hide = True
                if autofilter and filter_hidden_row == n:
                    hide = True
            rows.append(_row(n, f"row{n}", hidden=hide))
        parts[f"xl/worksheets/sheet{i}.xml"] = SHEET.format(cols=cols, auto=auto, rows="".join(rows))

    names_xml = ""
    if hidden_name:
        names_xml = '<definedNames><definedName name="SecretRange" hidden="1">Visible!$A$1:$A$2</definedName></definedNames>'
    parts["xl/workbook.xml"] = WB.format(sheets="".join(sheet_tags), names=names_xml)
    parts["xl/_rels/workbook.xml.rels"] = WB_RELS.format(rels="".join(rels))
    parts["[Content_Types].xml"] = CT.format(
        overrides="".join(overrides)
        + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    )
    with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data in parts.items():
            zf.writestr(name, data)
    return dest

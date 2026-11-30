> **Need to see what a workbook is still hiding before you email it? Start here.**
> xlsx-hidden lists hidden and very hidden sheets, hidden rows and columns, and hidden defined names in an `.xlsx`. It scans first and does not change the file.

<div align="center">

# xlsx-hidden

**What is hidden in this workbook?**

[![CI](https://github.com/purkat0301-sys/xlsx-hidden/actions/workflows/ci.yml/badge.svg)](https://github.com/purkat0301-sys/xlsx-hidden/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](pyproject.toml)
[![Dependencies: 0](https://img.shields.io/badge/dependencies-0-brightgreen.svg)](pyproject.toml)

<img src="docs/messy.svg" alt="xlsx-hidden listing a hidden sheet, a very hidden sheet, hidden rows and a column, and a hidden defined name" width="900">

<sub>Real output on the made-up workbook in <a href="examples">examples/</a>. Made with <a href="https://github.com/purkat0301-sys/readme-shots">readme-shots</a>.</sub>

</div>

---

## Why

A hidden sheet, a very hidden sheet (the kind the Excel UI does not unhide from the tab menu), or a column of figures with `hidden="1"` will not show in a quick glance of the file you are about to share. xlsx-hidden prints the inventory so you can look, then decide. It does not unhide or delete anything. To strip author names and other document properties, see [xlsx-scrub](https://github.com/purkat0301-sys/xlsx-scrub).

## Quick start

```bash
pip install git+https://github.com/purkat0301-sys/xlsx-hidden

xlsx-hidden workbook.xlsx
xlsx-hidden workbook.xlsx --ignore-filter
xlsx-hidden workbook.xlsx --format json
```

Exit 1 when anything is hidden, so it can run in CI.

## What it reports

| Kind | Level | Meaning |
|---|---|---|
| `sheet` | `hidden` / `veryHidden` | A sheet whose workbook state is hidden or very hidden |
| `row` | `hidden` | A row with `hidden="1"` (and not only by a filter) |
| `row` | `filter-hidden` | A hidden row that sits inside an AutoFilter range |
| `column` | `hidden` | A column with `hidden="1"` or width 0 |
| `name` | `hidden` | A defined name with `hidden="1"` |

`--ignore-filter` drops `filter-hidden` rows, which are often just the rows an AutoFilter has collapsed.

## Use it in CI

```yaml
- run: pip install git+https://github.com/purkat0301-sys/xlsx-hidden
- run: xlsx-hidden reports/*.xlsx
```

## Limitations

- Reads `.xlsx` / `.xlsm`. Not `.xls`, `.xlsb` or `.ods`. Encrypted files are refused.
- Hidden objects, comments and drawings are not listed in 0.1.0.
- AutoFilter detection is a range check: a hidden row inside the filter range is tagged `filter-hidden`, even if it was hidden by hand.
- Tested on made-up workbooks, not on a live shared-drive corpus.

## Compared with other options

[sheet-audit](https://github.com/purkat0301-sys/sheet-audit) mentions hidden sheets as a note while it looks for broken formulas. xlsx-hidden is the inventory of hidden sheets, very hidden sheets, rows, columns and names. A GitHub search on 2026-12-01 found no dedicated CLI for that inventory.

Related: [xlsx-scrub](https://github.com/purkat0301-sys/xlsx-scrub), [xlsx-links](https://github.com/purkat0301-sys/xlsx-links), [sheet-audit](https://github.com/purkat0301-sys/sheet-audit).

## Develop

```bash
python -m pip install -r requirements-dev.txt -e .
python -m pytest
```

Dependencies are pinned in `requirements-dev.txt`, and the workflow actions are pinned to commit SHAs. Plan: [ROADMAP.md](ROADMAP.md). Changes: [CHANGELOG.md](CHANGELOG.md). How it was checked: [docs/EVAL.md](docs/EVAL.md).

## License

MIT, see [LICENSE](LICENSE).

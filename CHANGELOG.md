# Changelog

## 0.1.0 - 2026-12-01

- List hidden and very hidden sheets, hidden rows and columns, and hidden defined names in `.xlsx` / `.xlsm`.
- Rows inside an AutoFilter range are tagged `filter-hidden`; `--ignore-filter` skips them.
- `--format json`. Exit 1 when anything is hidden.
- Zero runtime dependencies. Tests and example outputs are checked on Python 3.10-3.13.

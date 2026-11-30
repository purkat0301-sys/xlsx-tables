> **Need to see which Excel tables a workbook still defines, and which columns they cover, before you rename a sheet? Start here.**
> xlsx-tables lists every classic Excel table (ListObject) in an `.xlsx`: the sheet, the name, the range, header and totals rows, and the column headers. It does not change the file.

<div align="center">

# xlsx-tables

**Which Excel tables are in this workbook, and what do they cover?**

[![CI](https://github.com/purkat0301-sys/xlsx-tables/actions/workflows/ci.yml/badge.svg)](https://github.com/purkat0301-sys/xlsx-tables/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](pyproject.toml)
[![Dependencies: 0](https://img.shields.io/badge/dependencies-0-brightgreen.svg)](pyproject.toml)

<img src="docs/tables.svg" alt="xlsx-tables listing an OrderLines table, its range and its column headers" width="900">

<sub>Real output on the made-up workbook in <a href="examples">examples/</a>. Made with <a href="https://github.com/purkat0301-sys/readme-shots">readme-shots</a>.</sub>

</div>

---

## Why

Structured references such as `OrderLines[Qty]` depend on a table name and its columns. When you are about to rename a sheet, delete a column, or copy a template, those tables are easy to miss. xlsx-tables prints the inventory.

## Quick start

```bash
pip install git+https://github.com/purkat0301-sys/xlsx-tables

xlsx-tables workbook.xlsx
xlsx-tables workbook.xlsx --format json
```

Exit 0 after a successful read. This is an inventory, not a pass/fail lint. Exit 2 if the file cannot be read.

## What it reports

Each line is `sheet`, `name`, `range`, the column count, and the column headers. A totals row, a header-row count other than 1, or a display name that differs from the table name, is noted in parentheses.

## Use it in CI

```yaml
- run: pip install git+https://github.com/purkat0301-sys/xlsx-tables
- run: xlsx-tables templates/*.xlsx
```

## Limitations

- Reads `.xlsx` / `.xlsm`. Not `.xls`, `.xlsb` or `.ods`. Encrypted files are refused.
- Only tables reached through the worksheet relationships (`xl/tables/table*.xml`) are listed.
- The tool lists names and ranges; it does not expand structured references or check formulas. For broken formulas that use tables, see [sheet-audit](https://github.com/purkat0301-sys/sheet-audit).
- Tested on made-up workbooks, not on a live shared-drive corpus.

## Compared with other options

Spreadsheet libraries can expose tables as part of a general API, and [sheet-audit](https://github.com/purkat0301-sys/sheet-audit) reads tables so it can follow structured references while looking for broken formulas. xlsx-tables is a dedicated inventory CLI. A GitHub search on 2026-12-01 found writers and pandas helpers named along the same lines, not a zero-dependency table inventory. Related: [xlsx-lists](https://github.com/purkat0301-sys/xlsx-lists), [xlsx-pivots](https://github.com/purkat0301-sys/xlsx-pivots), [xlsx-hidden](https://github.com/purkat0301-sys/xlsx-hidden).

## Develop

```bash
python -m pip install -r requirements-dev.txt -e .
python -m pytest
```

Dependencies are pinned in `requirements-dev.txt`, and the workflow actions are pinned to commit SHAs. Plan: [ROADMAP.md](ROADMAP.md). Changes: [CHANGELOG.md](CHANGELOG.md). How it was checked: [docs/EVAL.md](docs/EVAL.md).

## License

MIT, see [LICENSE](LICENSE).

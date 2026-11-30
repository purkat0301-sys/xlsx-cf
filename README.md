> **Need to see which conditional formatting rules a workbook still enforces, and which cells they cover, before you insert a column? Start here.**
> xlsx-cf lists every classic conditional formatting rule in an `.xlsx`: the sheet, the range, the type, the operator, the formula and the priority. It does not change the file.

<div align="center">

# xlsx-cf

**Which conditional formatting rules are in this workbook, and what do they cover?**

[![CI](https://github.com/purkat0301-sys/xlsx-cf/actions/workflows/ci.yml/badge.svg)](https://github.com/purkat0301-sys/xlsx-cf/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](pyproject.toml)
[![Dependencies: 0](https://img.shields.io/badge/dependencies-0-brightgreen.svg)](pyproject.toml)

<img src="docs/rules.svg" alt="xlsx-cf listing a greater-than rule on an amount column and a contains-text rule on a status column" width="900">

<sub>Real output on the made-up workbook in <a href="examples">examples/</a>. Made with <a href="https://github.com/purkat0301-sys/readme-shots">readme-shots</a>.</sub>

</div>

---

## Why

A rule can still highlight `A2:A20` after you insert a column, or search for a status word on a range that no longer holds status. xlsx-cf prints the inventory so you can see the rules before you change the sheet.

## Quick start

```bash
pip install git+https://github.com/purkat0301-sys/xlsx-cf

xlsx-cf workbook.xlsx
xlsx-cf workbook.xlsx --format json
```

Exit 0 after a successful read. This is an inventory, not a pass/fail lint. Exit 2 if the file cannot be read.

## What it reports

Each line is `sheet`, `range`, `type`, optional `operator`, the formula Excel stored, and `priority` when it is present.

## Use it in CI

```yaml
- run: pip install git+https://github.com/purkat0301-sys/xlsx-cf
- run: xlsx-cf templates/*.xlsx
```

## Limitations

- Reads `.xlsx` / `.xlsm`. Not `.xls`, `.xlsb` or `.ods`. Encrypted files are refused.
- Only classic `conditionalFormatting` / `cfRule` elements are listed in 0.1.0. Excel's newer `x14:conditionalFormatting` extension is not read, so some rules created by recent Excel versions may be missing.
- Colour scales, data bars and icon sets are listed by type; their scale stops are not expanded.
- Tested on made-up workbooks, not on a live shared-drive corpus.

## Compared with other options

Spreadsheet libraries can expose conditional formatting as part of a general API. A GitHub search on 2026-12-01 found generators and a link finder that also walks conditional formatting, not a dedicated zero-dependency inventory CLI. Related: [xlsx-lists](https://github.com/purkat0301-sys/xlsx-lists), [xlsx-tables](https://github.com/purkat0301-sys/xlsx-tables), [sheet-audit](https://github.com/purkat0301-sys/sheet-audit).

## Develop

```bash
python -m pip install -r requirements-dev.txt -e .
python -m pytest
```

Dependencies are pinned in `requirements-dev.txt`, and the workflow actions are pinned to commit SHAs. Plan: [ROADMAP.md](ROADMAP.md). Changes: [CHANGELOG.md](CHANGELOG.md). How it was checked: [docs/EVAL.md](docs/EVAL.md).

## License

MIT, see [LICENSE](LICENSE).

# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Status

This repository holds a single deliverable: `Controle-de-Contas.xlsx`, a personal
bill-tracking spreadsheet in Portuguese (pt-BR). There is no application source code,
build system, or test suite — the workbook itself is the product.

## Commands

There is no build or test tooling. To inspect or verify the workbook:

```bash
pip install openpyxl                     # only dependency needed to read/write it
markitdown Controle-de-Contas.xlsx       # quick text dump of every sheet
```

Formula recalculation requires the LibreOffice Calc module, which is **not** part of the
base image (`libreoffice-core` alone cannot open any document — every load fails with
"source file could not be loaded"). Install it first:

```bash
apt-get update && apt-get install -y --no-install-recommends libreoffice-calc
```

Then recalculate with the `xlsx` skill's helper, which rewrites the file in place and
reports formula errors:

```bash
python3 <xlsx-skill>/scripts/recalc.py Controle-de-Contas.xlsx
```

## Architecture

Six sheets, in this dependency order:

- **Dashboard** — the only place the reference period is set (`C4` = year, `C5` = month,
  1–12). Every other sheet reads the year from here, so these two cells drive the whole
  workbook. KPIs pull from `Resumo Mensal` via `INDEX(range, $C$5)`; the "maiores despesas"
  block uses `LARGE` + `INDEX`/`MATCH` over the `Categorias` matrix. Holds all three charts.
- **Lançamentos** — the only data-entry sheet, rows 2–601. Columns A–K are typed by the
  user (with dropdowns fed from `Listas`); columns L (`Ano`), M (`Mês`) and N (`Situação`)
  are formulas derived from the due date and status. Every aggregation elsewhere is a
  `SUMIFS`/`COUNTIFS` over those helper columns, so the row range 2:601 is hardcoded in
  the summary sheets — extending the table means extending those ranges too.
- **Resumo Mensal** — 12 month rows (row 6 = January … row 17 = December), plus a total
  row. Column K is a running cumulative saldo that restarts each reference year.
- **Categorias** — category × month matrix. Row 5 holds the month *numbers* used as
  `SUMIFS` criteria; row 6 holds the visible labels. Two blocks: expenses (with budget
  columns P–S) and income.
- **Listas** — source ranges for every data validation dropdown. Column M
  (`Todas as Categorias`) is the union of the expense and income category lists and is
  what the `Categoria` dropdown points at; new categories must be added there as well.
- **Instruções** — user-facing guide, colour legend, and calculation rules.

Conventions used throughout: blue font = user-typed input, green font = cross-sheet link,
black = formula, yellow fill = cell meant to be filled in. Everything is Arial. Amounts
use the `R$ #,##0.00` format with zeros rendered as `-`.

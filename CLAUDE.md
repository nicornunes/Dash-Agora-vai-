# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Status

This repository holds a single deliverable: `Controle-de-Contas.xlsx`, a personal
bill-tracking spreadsheet in Portuguese (pt-BR), plus the scripts that generate it.
There is no application code or test suite — the workbook itself is the product.

**Never hand-edit the committed `.xlsx`.** It is build output: change
`scripts/gerar_planilha.py` and rebuild, or the next build silently reverts the edit.

## Commands

```bash
./scripts/build.sh    # generate -> recalculate in LibreOffice -> mark fullCalcOnLoad
```

`build.sh` is the whole pipeline and is idempotent. Its three stages, if you need them
separately:

1. `python3 scripts/gerar_planilha.py [saida.xlsx]` — writes the workbook. Formulas are
   written as text with **no cached values**, so at this point `data_only=True`,
   `pandas`, and most previewers read every formula cell as `None`.
2. `python3 <xlsx-skill>/scripts/recalc.py Controle-de-Contas.xlsx 120` — LibreOffice
   computes every formula and rewrites the file in place, reporting any formula errors.
   `build.sh` locates `recalc.py` under `~/.claude/skills`.
3. `python3 scripts/forcar_recalculo.py Controle-de-Contas.xlsx` — patches
   `fullCalcOnLoad="1"` into `xl/workbook.xml` through the zip, preserving the cached
   values that step 2 just wrote. Without it LibreOffice opens the file without
   recalculating (its default for `.xlsx`) and the `TODAY()`-driven `Situação` column
   stays frozen at build time.

To inspect the result: `markitdown Controle-de-Contas.xlsx` for a text dump, or
`load_workbook(..., data_only=True)` for the cached values.

Step 2 needs the LibreOffice **Calc** module. Some base images ship `libreoffice-core`
alone, which cannot open any document — every load fails with "source file could not be
loaded" and the macro-driven recalc hangs instead of erroring. `build.sh` checks for
`/usr/lib/libreoffice/share/registry/calc.xcd` and tells you to run:

```bash
apt-get update && apt-get install -y --no-install-recommends libreoffice-calc
```

Note that LibreOffice rewrites cross-sheet references on save, and different builds
normalize sheet-name quoting differently (`'Lançamentos'!$A$1` vs `Lançamentos!$A$1`).
That churns a few hundred cells in the diff without changing anything; compare formulas
with the quoting normalized before concluding a rebuild changed behaviour.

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

`gerar_planilha.py` defaults `ANO_REF`/`MES_REF` to today, so a rebuild moves the
Dashboard's opening period and the six `EXEMPLO` rows to the current month. Rebuilding on
a different date therefore produces a legitimately different file — that is not a
regression.

Only Excel-2007-era functions are used (`SUMIFS`, `COUNTIFS`, `INDEX`, `MATCH`, `LARGE`,
`IFERROR`), because the LibreOffice used for verification cannot evaluate `XLOOKUP`,
`FILTER`, `UNIQUE` and friends, and openpyxl writes no spill metadata for array
functions.

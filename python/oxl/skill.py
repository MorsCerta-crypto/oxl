"""Read, analyze, edit, create, recalculate, and compare `.xlsx` workbooks with `oxl` (Rust-backed, preservation-first).

Untouched ZIP parts (charts, drawings, styles, themes) pass through byte-identical; shared strings use copy-on-write.

- import: `from oxl import Workbook, compare, e`
- open/create: `Workbook.open(path)` | `Workbook.from_bytes(data)` | `Workbook.new()`
- inspect: `wb.overview()` compact sheet/table/sample Markdown; `wb.sheets`; `wb.tables`; `wb.names`; `sh = wb["Sheet1"]`; `sh.dimension`; `sh.to_markdown(ref=None, max_rows=30, max_cols=15, formulas=False)`
- read cells: `sh["B2"].value`, `.formula`, `.cached`, `.stale`, `.dependents`; `sh["A1:C4"].values`
- write cells: `sh["B2"] = 1200` (value); `sh["C2"] = "=B2*1.19"` (formula); `sh["A1:C2"] = [[...], [...]]` (block); `sh.clear("A2:C10")` clears values/formulas keeping styles
- sheets: `wb.add_sheet("Plan")` -> `Sheet`; `wb.rename_sheet("Sheet1", "Inputs")`; `wb.remove_sheet("Old")` (fails on last sheet)
- tables (`ListObject`): `t = wb.tables["Orders"]`; `t.columns`; `t.get(Id=4711)`; `t.where(Status="Open")`; `row["Status"] = "Paid"`; `t.append({...})` syncs `ref`, `autoFilter`, row styles, `<calculatedColumnFormula>`
- recalculate: `wb.recalculate()` evaluates supported formulas in-process (arithmetic, `SUM`/`AVERAGE`/`MIN`/`MAX`/`COUNT`/`IF`/`IFERROR`/`SUMIF`/`SUMIFS`/`COUNTIF`/`COUNTIFS`/`VLOOKUP`/`INDEX`/`MATCH`/`CONCAT`, table refs `[@Col]`) and writes `<v>` caches; inspect returned `issues` for unsupported formulas or errors
- raw XML: `sh.xml(e.autoFilter(ref="A1:D10"))` attaches in SpreadsheetML schema order
- validate/save: `wb.validate()`; `wb.save(path)` or `wb.to_bytes()`
- compare: `compare(before, after)` accepts `Workbook`, `Path`, `str`, or `bytes` -> `{added_sheets, removed_sheets, cells, tables, summary}`; `wb.diff()` returns in-session mutation log
"""

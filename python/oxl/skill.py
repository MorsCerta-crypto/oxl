"""Read, analyze, edit, create, recalculate, audit, and compare `.xlsx` workbooks with `oxl` (Rust-backed, preservation-first).

Untouched ZIP parts (charts, drawings, styles, themes) pass through byte-identical; shared strings use copy-on-write.

- import: `import oxl` (`doc(oxl.skill)`) or `from oxl import Workbook, compare, e`; root helpers: `get_column_letter`, `column_index_from_string`, `coordinate_from_string`, `coordinate_to_tuple`, `range_boundaries`, `quote_sheetname`, `parse_formula`, `translate_formula`
- open/create: `Workbook.open(path)`, `Workbook.from_bytes(data)`, `Workbook.new()`
- inspect: `wb.overview(max_sample_rows=5, max_cols=12)` compact Markdown; `wb.sheets` -> `list[str]` (sheet names, index with `wb[name]`); `wb.active` -> `Sheet`; `wb.tables`; `wb.names`; `sh.dimension` (`str | None`), `sh.max_row`, `sh.max_col` (`int`, 0 if empty)
- read ranges/views: `sh.to_markdown(ref=None, max_rows=30, max_cols=15, formulas=False, skip_empty=False)`; `sh.preview(ref=None, max_rows=30, max_cols=15)`; `sh.cells(non_empty=False)` sparse dicts (`non_empty=True` drops styled-blank cells); `sh.stats()`; `sh.detect_tables()`; `sh.read_columns(cols, row_start=None, row_end=None)`; `sh.query(region=None, select=None, filters=None, group_by=None, aggs=None, limit=None, offset=0)`
- read cells: `sh["B2"].value`, `.formula`, `.cached`, `.stale`, `.dependents`, `.precedents`, `.trace()`; `sh["A1:C4"].values`
- write cells: `sh["B2"] = 1200` (value); `sh["C2"] = "=B2*1.19"` (formula); `sh["A1:C2"] = [[...], [...]]` (block); `sh.clear("A2:C10")` clears values/formulas keeping styles
- sheets: `wb.add_sheet("Plan")` -> `Sheet`; `wb.rename_sheet("Sheet1", "Inputs")`; `wb.remove_sheet("Old")` (fails on last sheet)
- tables (`ListObject`): `t = wb.tables["Orders"]`; `t.columns`; `t.get(Id=4711)`; `t.where(Status="Open")`; `row["Status"] = "Paid"`; `t.append({...})` syncs `ref`, `autoFilter`, row styles, `<calculatedColumnFormula>`
- recalculate/audit: `wb.recalculate()` evaluates supported formulas in-process and writes `<v>` caches -> `{evaluated, unsupported, errors, cycles}`; `wb.audit()` checks stale/missing caches, errors, cycles, blank divisors, external links, unresolved refs, unsupported impacts, row/column formula inconsistencies, sum checks; `wb.precedents(sheet, ref)`, `wb.dependents(sheet, ref)`, `wb.trace(sheet, ref, max_depth=8, direction="precedents")`
- raw XML: `sh.xml(e.autoFilter(ref="A1:D10"))` attaches in SpreadsheetML schema order
- validate/save: `wb.validate()`; `wb.save(path)` or `wb.to_bytes()`
- compare: `compare(before, after)` accepts `Workbook`, `Path`, `str`, or `bytes` -> `{added_sheets, removed_sheets, cells, tables, summary}` (auto-evaluates uncached `before` formulas when `after` has values so cache hydration is not reported as edits); `wb.diff()` returns in-session mutation log
"""

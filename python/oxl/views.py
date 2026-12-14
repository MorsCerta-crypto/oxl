"""Thin Python views over the native Rust `oxl._native.NativeWorkbook` owner.

```{python}
wb = Workbook.new()
sh = wb["Sheet1"]
sh["A1:B2"] = [["Item", "Price"], ["Widget", 42]]
sh["B3"] = "=B2*2"
wb.recalculate()
assert sh["B3"].value == 84
```
"""
# - order: 1
# - title: Workbook views

from __future__ import annotations

from pathlib import Path
from typing import Any, Iterator

from . import _native
from .build import XmlExpr

__all__ = ["Workbook", "Sheet", "Cell", "Range", "Table", "TableRow", "Tables", "SheetXml", "PackageView", "compare"]

_FormulaCell = tuple[str, str]
_ValueRow = list[Any]


class PackageView:
    "Read-only inspection view over the underlying ZIP/OPC package."

    def __init__(self, native: _native.NativeWorkbook) -> None: self._native = native

    @property
    def parts(self) -> list[str]: return self._native.part_names()

    def read(self, part: str) -> bytes: return self._native.read_part_bytes(part)
    def __contains__(self, part: str) -> bool: return part in self.parts
    def __repr__(self) -> str: return f"PackageView(parts={len(self.parts)})"


class SheetXml:
    "Escape hatch to the live worksheet XML tree (auto-placed in SpreadsheetML schema order)."

    def __init__(self, native: _native.NativeWorkbook, sheet_name: str) -> None: self._native, self._sheet = native, sheet_name

    def __call__(self, expr: XmlExpr | str, *, index: int | None = None) -> SheetXml:
        "Attach an XML expression to `<worksheet>` in schema order (or at explicit `index`)."
        xml_str = expr.to_xml() if isinstance(expr, XmlExpr) else str(expr)
        self._native.sheet_attach_xml(self._sheet, xml_str, index)
        return self

    def __str__(self) -> str: return self._native.sheet_xml(self._sheet)
    def __repr__(self) -> str: return f"SheetXml({self._sheet!r})"


class Cell:
    "Live view onto a single worksheet cell separating value, formula, and cached/stale state."

    def __init__(self, native: _native.NativeWorkbook, sheet: str, ref: str) -> None:
        self._native, self._sheet, self.ref = native, sheet, ref.upper()

    def _info(self) -> dict[str, Any]: return self._native.get_cell(self._sheet, self.ref)

    @property
    def value(self) -> Any: return self._info()["value"]

    @value.setter
    def value(self, val: Any) -> None: self._native.set_cell_value(self._sheet, self.ref, val)

    @property
    def formula(self) -> str | None: return self._info()["formula"]

    @formula.setter
    def formula(self, expr: str) -> None: self._native.set_cell_formula(self._sheet, self.ref, expr)

    @property
    def cached(self) -> Any: return self._info()["cached"]

    @property
    def stale(self) -> bool: return bool(self._info()["stale"])

    @property
    def style(self) -> int | None: return self._info()["style_index"]

    @property
    def dependents(self) -> list[_FormulaCell]:
        "All formula cells `(sheet, ref)` transitively depending on this cell."
        return self._native.dependents(self._sheet, self.ref)

    @property
    def precedents(self) -> list[_FormulaCell]:
        "All input cells `(sheet, ref)` transitively feeding this cell."
        return self._native.precedents(self._sheet, self.ref)

    def trace(self, *, max_depth: int = 8) -> dict[str, Any]:
        "Trace this cell's inputs recursively across sheets."
        return self._native.trace(self._sheet, self.ref, max_depth)

    def __repr__(self) -> str:
        info = self._info()
        if info["formula"] is not None:
            stale_tag = ", stale=True" if info["stale"] else ""
            return f"Cell({self._sheet}!{self.ref}, formula={info['formula']!r}, cached={info['cached']!r}{stale_tag})"
        return f"Cell({self._sheet}!{self.ref}, value={info['value']!r})"


_CellRow = list[Cell]


class Range:
    "Live view onto a rectangular A1:D10 range supporting block read and block write."

    def __init__(self, native: _native.NativeWorkbook, sheet: str, ref: str) -> None:
        self._native, self._sheet, self.ref = native, sheet, ref.upper()

    @property
    def values(self) -> list[_ValueRow]:
        grid = self._native.get_range(self._sheet, self.ref)
        return [[c["value"] for c in row] for row in grid]

    @values.setter
    def values(self, rows: Any) -> None: self._native.set_range(self._sheet, self.ref, rows)

    @property
    def cells(self) -> list[_CellRow]:
        grid = self._native.get_range(self._sheet, self.ref)
        return [[Cell(self._native, self._sheet, c["ref"]) for c in row] for row in grid]

    def __repr__(self) -> str:
        grid = self._native.get_range(self._sheet, self.ref)
        rows = len(grid)
        cols = len(grid[0]) if rows else 0
        return f"Range({self._sheet}!{self.ref}, shape=({rows}, {cols}))"


class Sheet:
    "Live view onto a worksheet."

    def __init__(self, native: _native.NativeWorkbook, name: str) -> None: self._native, self.name = native, name

    @property
    def xml(self) -> SheetXml: return SheetXml(self._native, self.name)

    @property
    def dimension(self) -> str | None:
        "Actual used A1 range of the sheet (e.g. 'A1:F3'), or None if empty."
        return self._native.sheet_dimension(self.name)

    @property
    def used_range(self) -> Range | None:
        "Live `Range` covering all occupied cells on the sheet, or None if empty."
        dim = self.dimension
        return Range(self._native, self.name, dim) if dim else None

    def __getitem__(self, ref: str) -> Cell | Range:
        if ":" in ref: return Range(self._native, self.name, ref)
        return Cell(self._native, self.name, ref)

    def __setitem__(self, ref: str, val: Any) -> None:
        if ":" in ref:
            self._native.set_range(self.name, ref, val)
            return
        if isinstance(val, str) and val.startswith("="): self._native.set_cell_formula(self.name, ref, val)
        else: self._native.set_cell_value(self.name, ref, val)

    def clear(self, ref: str) -> int:
        "Clear cell values and formulas in `ref` (single cell or A1:D10 range), preserving styles."
        return self._native.clear_range(self.name, ref)

    def stats(self) -> dict[str, Any]:
        "Stream exact row/column counts, formula counts, and per-column control sums."
        return self._native.sheet_stats(self.name)

    def read_columns(self, cols: list[str], *, row_start: int | None = None, row_end: int | None = None) -> dict[str, Any]:
        "Stream-read specific columns (letters or first-row header names) with cell provenance."
        return self._native.read_columns(self.name, list(cols), row_start, row_end)

    def query(self, *, region: str | None = None, select: list[str] | None = None, filters: list[tuple] | None = None,
        group_by: list[str] | None = None, aggs: list[dict] | None = None, limit: int | None = None, offset: int = 0) -> dict[str, Any]:
        "Filter, project, and aggregate rows in Rust with cell-level provenance."
        return self._native.query_sheet(self.name, region, select, filters, group_by, aggs, limit, offset)

    def detect_tables(self) -> list[dict]:
        "Detect contiguous data tables and repeated header rows via streaming XML."
        return self._native.detect_tables(self.name)

    def to_markdown(self, ref: str | None = None, *, max_rows: int = 30, max_cols: int = 15, formulas: bool = False) -> str:
        "Render `ref` (or the sheet's used range, bounded in Rust before reading) as a compact Markdown table."
        preview = self._native.preview_grid(self.name, ref, max_rows, max_cols)
        grid, target = preview["rows"], preview["target_ref"]
        if not grid or not grid[0]: return f"*(empty sheet {self.name!r})*" if ref is None else f"*(empty range {ref})*"
        total_r, total_c = preview["total_rows"], preview["total_cols"]
        def _fmt(c: dict[str, Any]) -> str:
            val = c["formula"] if (formulas and c["formula"]) else c["value"]
            return "" if val is None else str(val).replace("|", r"\|").replace("\n", " ")
        col_letters = ["".join(ch for ch in c["ref"] if ch.isalpha()) for c in grid[0]]
        lines = ["| Row | " + " | ".join(col_letters) + " |", "|---:|" + "|".join(["---"] * len(col_letters)) + "|"]
        for row in grid:
            rnum = "".join(ch for ch in row[0]["ref"] if ch.isdigit())
            lines.append(f"| {rnum} | " + " | ".join(_fmt(c) for c in row) + " |")
        if preview["truncated"]:
            lines.append(f"\n*(truncated preview: showing {len(grid)}/{total_r} rows, {len(grid[0])}/{total_c} cols of `{target}`)*")
        return "\n".join(lines)

    def __repr__(self) -> str:
        dim = self.dimension
        return f"Sheet({self.name!r}, dimension={dim!r})" if dim else f"Sheet({self.name!r})"


class TableRow:
    "Live row inside an Excel Table (`ListObject`) — reads and writes directly against Rust."

    def __init__(self, native: _native.NativeWorkbook, table_name: str, excel_row: int) -> None:
        self._native, self._table, self.row = native, table_name, excel_row

    def __getitem__(self, col: str) -> Any: return self._native.table_get_cell(self._table, self.row, col)
    def __setitem__(self, col: str, val: Any) -> None: self._native.table_set_cell(self._table, self.row, col, val)
    def to_dict(self) -> dict[str, Any]: return dict(self._native.table_get_row(self._table, self.row))
    def __repr__(self) -> str: return f"TableRow({self._table!r}, row={self.row}, {self.to_dict()!r})"


def _merge_filters(filters: dict[str, Any] | None, kwargs: dict[str, Any]) -> dict[str, Any]:
    merged = dict(filters) if filters is not None else {}
    merged.update(kwargs)
    return merged


class Table:
    "Semantic view onto an Excel Table (`xl/tables/table*.xml`)."

    def __init__(self, native: _native.NativeWorkbook, name: str) -> None: self._native, self.name = native, name

    def _meta(self) -> dict[str, Any]:
        for t in self._native.tables():
            if t["name"] == self.name or t["display_name"] == self.name: return t
        raise _native.NotFoundError(f"table {self.name!r} not found")

    @property
    def sheet(self) -> str: return self._meta()["sheet"]

    @property
    def ref(self) -> str: return self._meta()["ref"]

    @property
    def columns(self) -> list[str]: return list(self._meta()["columns"])

    @property
    def calculated_columns(self) -> dict[str, str]: return dict(self._meta()["calculated_columns"])

    @property
    def rows(self) -> list[TableRow]: return [TableRow(self._native, self.name, r["row"]) for r in self._native.table_rows(self.name)]

    def where(self, filters: dict[str, Any] | None = None, /, **kwargs: Any) -> list[TableRow]:
        "Filter rows by dict (for column names with spaces/symbols) and/or keyword arguments."
        merged = _merge_filters(filters, kwargs)
        return [TableRow(self._native, self.name, r["row"]) for r in self._native.table_where(self.name, merged)]

    def get(self, filters: dict[str, Any] | None = None, /, **kwargs: Any) -> TableRow:
        "Return the single matching row, raising NotFoundError or DuplicateKeyError otherwise."
        r = self._native.table_get(self.name, _merge_filters(filters, kwargs))
        return TableRow(self._native, self.name, r["row"])

    def append(self, rows: dict | list[dict]) -> str:
        "Append one row dict or a list of row dicts, syncing table ref, autoFilter, styles, and calculatedColumnFormulas."
        batch = [rows] if isinstance(rows, dict) else list(rows)
        return self._native.table_append(self.name, batch)

    def __len__(self) -> int: return len(self._native.table_rows(self.name))
    def __iter__(self) -> Iterator[TableRow]: return iter(self.rows)

    def __repr__(self) -> str:
        m = self._meta()
        return f"Table({m['name']!r}, sheet={m['sheet']!r}, ref={m['ref']!r}, columns={m['columns']!r})"


class Tables:
    "Mapping view over all Excel tables in a workbook."

    def __init__(self, native: _native.NativeWorkbook) -> None: self._native = native

    def names(self) -> list[str]: return [t["name"] for t in self._native.tables()]

    def __getitem__(self, name: str) -> Table:
        if name not in self: raise _native.NotFoundError(f"table {name!r} not found (available: {self.names()!r})")
        return Table(self._native, name)

    def __contains__(self, name: str) -> bool: return any(t["name"] == name or t["display_name"] == name for t in self._native.tables())

    def __iter__(self) -> Iterator[Table]: return (Table(self._native, name) for name in self.names())
    def __len__(self) -> int: return len(self._native.tables())
    def __repr__(self) -> str: return f"Tables({self.names()!r})"


class Workbook:
    "Preservation-first Excel workbook backed by a shared native Rust core."

    def __init__(self, native: _native.NativeWorkbook, source: str | None = None) -> None: self._native, self._source = native, source

    @classmethod
    def open(cls, path: str | Path) -> Workbook:
        p = str(path)
        return cls(_native.NativeWorkbook.open(p), source=p)

    @classmethod
    def from_bytes(cls, data: bytes) -> Workbook: return cls(_native.NativeWorkbook.from_bytes(data), source="<bytes>")

    @classmethod
    def new(cls) -> Workbook: return cls(_native.NativeWorkbook.new(), source="<new>")

    @property
    def sheets(self) -> list[str]: return self._native.sheet_names()

    @property
    def names(self) -> dict[str, str]:
        "Defined names (`<definedName>`) in the workbook."
        return dict(self._native.defined_names())

    @property
    def tables(self) -> Tables: return Tables(self._native)

    @property
    def package(self) -> PackageView: return PackageView(self._native)

    def __getitem__(self, sheet_name: str) -> Sheet:
        if sheet_name not in self.sheets: raise _native.NotFoundError(f"sheet {sheet_name!r} not found (available: {self.sheets!r})")
        return Sheet(self._native, sheet_name)

    def __contains__(self, sheet_name: str) -> bool: return sheet_name in self.sheets

    def recalculate(self) -> dict[str, Any]:
        "Evaluate supported formulas in-process and write updated `<v>` caches back into the XML tree."
        return self._native.recalculate()

    def dependents(self, sheet: str, ref: str, *, recursive: bool = True) -> list[_FormulaCell]:
        "Return formula cells `(sheet, ref)` depending on `sheet!ref`."
        return self._native.dependents(sheet, ref, recursive)

    def precedents(self, sheet: str, ref: str, *, recursive: bool = True) -> list[_FormulaCell]:
        "Return input cells `(sheet, ref)` referenced by `sheet!ref`."
        return self._native.precedents(sheet, ref, recursive)

    def trace(self, sheet: str, ref: str, *, max_depth: int = 8) -> dict[str, Any]:
        "Trace formula inputs recursively across sheets up to `max_depth`."
        return self._native.trace(sheet, ref, max_depth)

    def audit(self) -> dict[str, Any]:
        "Non-destructively audit cached vs. recomputed formulas, errors, external links, inconsistencies, and sum checks."
        return self._native.audit()

    def add_sheet(self, name: str) -> Sheet:
        "Add a blank worksheet `name` and return its `Sheet` view."
        self._native.add_sheet(name)
        return Sheet(self._native, name)

    def remove_sheet(self, name: str) -> None:
        "Remove worksheet `name` (raises if it is the last remaining sheet)."
        self._native.remove_sheet(name)

    def rename_sheet(self, old_name: str, new_name: str) -> Sheet:
        "Rename worksheet `old_name` to `new_name` and return its `Sheet` view."
        self._native.rename_sheet(old_name, new_name)
        return Sheet(self._native, new_name)

    def overview(self, *, max_sample_rows: int = 5, max_cols: int = 12) -> str:
        "Return a compact Markdown overview of sheets, dimensions, tables, defined names, and sample rows."
        parts = [f"Sheets ({len(self.sheets)}): {', '.join(self.sheets)}"]
        if self.tables:
            tlist = ", ".join(f"{t.name} ({t.sheet}!{t.ref}, cols={t.columns})" for t in self.tables)
            parts.append(f"Tables: {tlist}")
        if self.names:
            nlist = ", ".join(f"{k}={v}" for k, v in list(self.names.items())[:15])
            parts.append(f"Defined names: {nlist}")
        for sname in self.sheets:
            sh = self[sname]
            dim = sh.dimension or "empty"
            parts.append(f"\n### {sname} (`{dim}`)")
            if sh.dimension: parts.append(sh.to_markdown(max_rows=max_sample_rows, max_cols=max_cols))
        return "\n".join(parts)

    def diff(self) -> dict[str, Any]: return self._native.diff()
    def validate(self) -> dict[str, Any]: return self._native.validate()
    def to_bytes(self) -> bytes: return self._native.to_bytes()
    def save(self, path: str | Path) -> None: self._native.save(str(path))

    def __repr__(self) -> str:
        src = f"{self._source!r}, " if self._source else ""
        return f"Workbook({src}sheets={self.sheets!r}, tables={self.tables.names()!r})"


def _coerce_wb(src: Workbook | str | Path | bytes | bytearray) -> Workbook:
    if isinstance(src, Workbook): return src
    if isinstance(src, (bytes, bytearray)): return Workbook.from_bytes(bytes(src))
    return Workbook.open(src)


def compare(before: Workbook | str | Path | bytes, after: Workbook | str | Path | bytes) -> dict[str, Any]:
    "Compare two `.xlsx` workbooks semantically across sheets, cells (values and formulas), and tables."
    return _native.compare(_coerce_wb(before)._native, _coerce_wb(after)._native)

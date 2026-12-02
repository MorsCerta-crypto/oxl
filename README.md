# oxl

Minimal, preservation-first Excel (`.xlsx`) library in Rust with thin Python bindings — modeled after [`AnswerDotAI/oxml`](https://github.com/AnswerDotAI/oxml).

## Highlights

- **One native owner (Rust), thin Python views:** No duplicated Python state or stale caches.
- **Byte-preservation by default:** Saving an untouched workbook returns the exact original bytes; edited saves raw-copy untouched ZIP parts (charts, themes, drawings, styles, media) verbatim.
- **Shared-String Copy-on-Write:** Changing `Aufträge!B2` never corrupts `Archiv!G19` even when both originally pointed to the same `sharedStrings.xml` entry.
- **Compile-time SDK Schema (`build.rs`):** Compiles `schema/metadata.json` directly into static Rust child-order and required-attribute validation tables with zero runtime JSON/SDK overhead.
- **Semantic Tables & Block Ranges:** `wb.tables["Aufträge"].get(Auftragsnummer=4711)`, `.append(...)` (syncing `ref`, `autoFilter`, row styles, and `<calculatedColumnFormula>`), plus block range writes `sh["A1:C4"] = rows`.
- **Date/DateTime via `styles.xml`:** Detects built-in and custom Excel date/time formats (`dd.mm.yyyy`, `dd.mm.yyyy hh:mm`, 1900 & 1904 systems) and roundtrips native Python `date`/`datetime`.
- **In-Process Formula Engine (`wb.recalculate()`):** Zero-extra-dependency pull-based Pratt parser & memoized evaluator supporting arithmetic, `SUM`/`AVERAGE`/`MIN`/`MAX`/`COUNT`/`IF`/`IFERROR`/`SUMIF`/`SUMIFS`/`COUNTIF`/`COUNTIFS`/`VLOOKUP`/`INDEX`/`MATCH`/`CONCAT`, structured table refs (`[@Netto]`), error propagation, cycle detection, transitive `cell.dependents`, and honest `Unsupported` fallback.
- **Escape Hatch (`e.`):** Attach raw SpreadsheetML XML expressions directly to the live tree in canonical SDK schema order.

## Quickstart

```python
import datetime as dt
from oxl import Workbook, e

wb = Workbook.open("vorlage.xlsx")
sh = wb["Aufträge"]
sh["B2"].value = "Bezahlt"
sh["E2"].value = dt.date(2026, 12, 2)

# Block range write
sh["A10:C11"] = [
    ["Nord", "Offen", 100],
    ["Süd", "Bezahlt", "=C10*1.19"],
]

# Semantic table lookup & append (inherits <calculatedColumnFormula> automatically)
tbl = wb.tables["Aufträge"]
row = tbl.get(Auftragsnummer=4711)
row["Status"] = "Bezahlt"
tbl.append({"Auftragsnummer": 4713, "Status": "Offen", "Netto": 500.0})

# Recalculate supported formulas in-process & inspect dependents
print(wb.recalculate())
print(sh["C2"].dependents)

# Escape hatch: inserts in canonical <worksheet> schema order
sh.xml(e.autoFilter(ref="A1:D10"))

print(wb.diff())
print(wb.validate())
wb.save("out.xlsx")
```

## Documentation

API documentation is built with [`fastship`](https://ship.fast.ai/) and published at <https://MorsCerta-crypto.github.io/oxl/>.

## Development

See [DEV.md](DEV.md) for the full workspace layout and release workflow.

```bash
# Pure Rust tests (no Python required)
cargo test --release

# Install editable dev environment, build extension, and run all Python + docstring tests
uv pip install --config-settings-package oxl:metadata-only=1 -e '.[dev]'
cargo develop
ship-test

# Style checks (Rust fastfmt + Python fastaistyle)
cargo fastfmt --check
chkstyle
```

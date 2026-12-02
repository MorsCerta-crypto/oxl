# Development

`oxl` is a PyO3/maturin workspace packaged with `fastship`, styled with `fastfmt` (Rust) and `fastaistyle`/`chkstyle` (Python).

## Layout

```text
src/            Pure Rust SpreadsheetML core (`oxl` crate, no PyO3 dependency)
py/             Unpublished PyO3 extension crate (`oxl-py` -> `oxl._native`)
python/oxl/     Thin public Python views (`Workbook`, `Sheet`, `Table`, `e`)
schema/         Compiled Open-XML-SDK SpreadsheetML child-order & required-attr metadata
scripts/        Offline Open-XML-SDK schema importer (`import_sdk.py`)
tests/          Rust integration tests (`native.rs`) and Python `pytest` suite (`test_oxl.py`)
```

## Commands

```bash
# Install dev tools and build editable extension
uv pip install --config-settings-package oxl:metadata-only=1 -e '.[dev]'
cargo develop

# Run Rust tests, literate docstrings, and pytest
cargo test --release
ship-test

# Format Rust and check Python style
cargo fastfmt
chkstyle

# Build documentation locally or build a release wheel
ship-docs
ship-rs-build
```

## Versioning & Release

The canonical version lives in `[workspace.package].version` in `Cargo.toml` and is inherited by `py/Cargo.toml`, exposed as `oxl.__version__`, and read dynamically by `pyproject.toml`.

1. Run `cargo test --release && cargo develop && ship-test`.
2. Run `cargo fastfmt --check` and `chkstyle`.
3. Confirm the version in `Cargo.toml` and run `ship-release` from `main` to tag `v<version>`, trigger the GitHub Actions release build, and bump the version.

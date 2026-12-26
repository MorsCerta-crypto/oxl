use std::collections::BTreeSet;

/// Structured record of a single cell mutation.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellChange {
    pub sheet: String, pub cell_ref: String,
    pub kind: String, // "value" | "formula"
    pub old_value: Option<String>, pub new_value: Option<String>,
}

/// Structured record of a table structural mutation (e.g. append rows).
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct TableChange { pub table: String, pub sheet: String, pub old_ref: String, pub new_ref: String, pub rows_added: usize }

/// Aggregated preview/diff report produced before or after saving.
#[derive(Debug, Clone, Default)]
pub struct DiffReport {
    pub dirty_parts: Vec<String>, pub removed_parts: Vec<String>, pub cell_changes: Vec<CellChange>, pub table_changes: Vec<TableChange>, pub needs_recalc: bool
}

#[derive(Debug, Default)]
pub struct ChangeLog { pub cell_changes: Vec<CellChange>, pub table_changes: Vec<TableChange>, pub needs_recalc: bool }

impl ChangeLog {
    pub fn record_cell(
        &mut self, sheet: impl Into<String>, cell_ref: impl Into<String>, kind: impl Into<String>, old_value: Option<String>, new_value: Option<String>) {
        self.cell_changes.push(CellChange { sheet: sheet.into(), cell_ref: cell_ref.into(), kind: kind.into(), old_value, new_value });
    }

    pub fn record_table(
        &mut self, table: impl Into<String>, sheet: impl Into<String>, old_ref: impl Into<String>, new_ref: impl Into<String>, rows_added: usize) {
        self.table_changes.push(TableChange { table: table.into(), sheet: sheet.into(), old_ref: old_ref.into(), new_ref: new_ref.into(), rows_added });
    }

    pub fn to_report(&self, dirty_parts: &BTreeSet<String>, removed_parts: &BTreeSet<String>) -> DiffReport {
        DiffReport { dirty_parts: dirty_parts.iter().cloned().collect(), removed_parts: removed_parts.iter().cloned().collect(),
            cell_changes: self.cell_changes.clone(), table_changes: self.table_changes.clone(), needs_recalc: self.needs_recalc }
    }
}

#[derive(Debug, Clone, Default)]
pub struct ValidationReport { pub errors: Vec<String>, pub checked_parts: Vec<String>, pub unchecked_notes: Vec<String> }

impl ValidationReport { pub fn is_valid(&self) -> bool { self.errors.is_empty() } }

use crate::coord::CellRef;
use crate::error::Result;
use crate::workbook::{CellValue, Workbook};
use std::collections::BTreeMap;

/// Cell-level difference between two workbooks.
#[derive(Debug, Clone, PartialEq)]
pub struct CompareCellDiff {
    pub sheet: String, pub cell_ref: String,
    pub kind: String, // "added" | "removed" | "value" | "formula" | "formula+value"
    pub old_value: Option<String>, pub new_value: Option<String>, pub old_formula: Option<String>, pub new_formula: Option<String>, pub delta: Option<f64>,
    pub role: String, // "input" | "formula_changed" | "formula_cascade" | "formula_recalc"
}

/// Table-level difference between two workbooks.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CompareTableDiff {
    pub table: String, pub sheet: String,
    pub kind: String, // "added" | "removed" | "resized"
    pub old_ref: Option<String>, pub new_ref: Option<String>,
}

/// Complete semantic diff between two `.xlsx` workbooks.
#[derive(Debug, Clone, Default)]
pub struct CompareReport {
    pub added_sheets: Vec<String>, pub removed_sheets: Vec<String>, pub cells: Vec<CompareCellDiff>, pub tables: Vec<CompareTableDiff>, pub summary: String
}

/// Compare two workbooks semantically across sheets, occupied cells (values and formulas), and tables.
pub fn compare(before: &Workbook, after: &Workbook) -> Result<CompareReport> {
    let b_sheets = before.sheet_names();
    let a_sheets = after.sheet_names();
    let b_set: BTreeSet<&str> = b_sheets.iter().map(String::as_str).collect();
    let a_set: BTreeSet<&str> = a_sheets.iter().map(String::as_str).collect();

    let added_sheets: Vec<String> = a_sheets.iter().filter(|s| !b_set.contains(s.as_str())).cloned().collect();
    let removed_sheets: Vec<String> = b_sheets.iter().filter(|s| !a_set.contains(s.as_str())).cloned().collect();
    let mut cells = Vec::new();
    let mut before_eval: Option<crate::calc::EvalSnapshot> = None;
    let date_1904 = before.is_date_1904();

    for sheet in &a_sheets {
        if b_set.contains(sheet.as_str()) {
            let mut coords: BTreeSet<CellRef> = before.occupied_cells(sheet)?.into_iter().collect();
            coords.extend(after.occupied_cells(sheet)?);
            for coord in coords {
                let old = before.get_cell_by_ref(sheet, coord)?;
                let new = after.get_cell_by_ref(sheet, coord)?;
                let eff_old = if old.formula.is_some() && old.value == CellValue::Empty && new.value != CellValue::Empty {
                    if before_eval.is_none() { before_eval = Some(crate::calc::evaluate_all(before)?); }
                    before_eval.as_ref().and_then(|s| s.values.get(&(sheet.clone(), coord))).and_then(|ev| ev.to_cell_value()).unwrap_or(CellValue::Empty)
                } else { old.value.clone() };
                let old_val = eff_old.as_display_string();
                let new_val = new.value.as_display_string();
                let same_val = old_val == new_val || (old.formula.is_some() && crate::audit::values_match(&eff_old, &new.value, date_1904).0);
                if old.formula == new.formula && same_val { continue; }
                let old_empty = old.value == CellValue::Empty && old.formula.is_none();
                let new_empty = new.value == CellValue::Empty && new.formula.is_none();
                let kind = if old_empty { "added" }
                else if new_empty { "removed" }
                else if old.formula != new.formula && !same_val { "formula+value" }
                else if old.formula != new.formula { "formula" }
                else { "value" };
                let delta = match (&eff_old, &new.value) { (CellValue::Number(a), CellValue::Number(b)) => Some(b - a), _ => None };
                cells.push(CompareCellDiff { sheet: sheet.clone(), cell_ref: coord.to_a1(), kind: kind.into(), old_value: old_val, new_value: new_val,
                    old_formula: old.formula, new_formula: new.formula, delta, role: "input".into() });
            }
        } else {
            for coord in after.occupied_cells(sheet)? {
                let new = after.get_cell_by_ref(sheet, coord)?;
                let new_val = new.value.as_display_string();
                if new_val.is_none() && new.formula.is_none() { continue; }
                let delta = match new.value { CellValue::Number(n) => Some(n), _ => None };
                cells.push(CompareCellDiff { sheet: sheet.clone(), cell_ref: coord.to_a1(), kind: "added".into(), old_value: None, new_value: new_val,
                    old_formula: None, new_formula: new.formula, delta, role: "input".into() });
            }
        }
    }

    let b_tables: BTreeMap<String, (String, String)> = before.tables()?.into_iter().map(|t| (t.name, (t.sheet_name, t.range.to_a1()))).collect();
    let a_tables: BTreeMap<String, (String, String)> = after.tables()?.into_iter().map(|t| (t.name, (t.sheet_name, t.range.to_a1()))).collect();
    let mut tables = Vec::new();
    for (name, (sheet, new_ref)) in &a_tables {
        match b_tables.get(name) {
            None => {
                tables.push(CompareTableDiff { table: name.clone(), sheet: sheet.clone(), kind: "added".into(), old_ref: None, new_ref: Some(new_ref.clone()) })
            }
            Some((_, old_ref)) if old_ref != new_ref => tables.push(CompareTableDiff { table: name.clone(), sheet: sheet.clone(), kind: "resized".into(),
                old_ref: Some(old_ref.clone()), new_ref: Some(new_ref.clone()) }),
            _ => {}
        }
    }
    for (name, (sheet, old_ref)) in &b_tables {
        if !a_tables.contains_key(name) {
            tables.push(CompareTableDiff { table: name.clone(), sheet: sheet.clone(), kind: "removed".into(), old_ref: Some(old_ref.clone()), new_ref: None });
        }
    }

    let graph = crate::audit::FormulaGraph::build(after)?;
    let changed_set: std::collections::HashSet<(String, CellRef)> =
        cells.iter().filter_map(|c| CellRef::parse(&c.cell_ref).ok().map(|cr| (c.sheet.clone(), cr))).collect();
    for c in &mut cells {
        if c.old_formula != c.new_formula { c.role = "formula_changed".into(); }
        else if c.new_formula.is_some() {
            let is_cascade = CellRef::parse(&c.cell_ref).ok().and_then(|cr| graph.forward.get(&(c.sheet.clone(), cr)))
                .is_some_and(|preds| preds.iter().any(|p| changed_set.contains(p)));
            c.role = if is_cascade { "formula_cascade".into() } else { "formula_recalc".into() };
        }
    }

    let mut parts = Vec::new();
    if !added_sheets.is_empty() { parts.push(format!("+{} sheet(s)", added_sheets.len())); }
    if !removed_sheets.is_empty() { parts.push(format!("-{} sheet(s)", removed_sheets.len())); }
    if !cells.is_empty() { parts.push(format!("{} cell(s) changed", cells.len())); }
    if !tables.is_empty() { parts.push(format!("{} table(s) changed", tables.len())); }
    let summary = if parts.is_empty() { "No differences".into() } else { parts.join(", ") };

    Ok(CompareReport { added_sheets, removed_sheets, cells, tables, summary })
}

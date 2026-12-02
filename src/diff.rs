use std::collections::BTreeSet;

/// Structured record of a single cell mutation.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellChange {
    pub sheet: String,
    pub cell_ref: String,
    pub kind: String, // "value" | "formula"
    pub old_value: Option<String>,
    pub new_value: Option<String>,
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

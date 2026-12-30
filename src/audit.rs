//! Formula dependency graph, cross-sheet tracing, and non-destructive workbook auditing.

use crate::calc::{self, BinOp, EvalSnapshot, EvalValue, Expr, collect_expr_deps, parse_formula};
use crate::coord::CellRef;
use crate::date;
use crate::error::Result;
use crate::workbook::{CellValue, TableMeta, Workbook, shift_a1_formula};
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

#[derive(Debug, Clone, PartialEq)]
pub struct TraceNode {
    pub sheet: String, pub cell_ref: String, pub value: Option<String>, pub formula: Option<String>, pub precedents: Vec<TraceNode>, pub truncated: bool,
    pub unresolved_volatile: bool
}

#[derive(Debug, Clone, PartialEq)]
pub struct StaleMismatch {
    pub sheet: String, pub cell_ref: String, pub formula: String, pub cached: Option<String>, pub computed: Option<String>, pub delta: Option<f64>
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct AuditCell { pub sheet: String, pub cell_ref: String, pub formula: Option<String>, pub detail: String }

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ExternalLinkIssue { pub source: String, pub target: String }

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct UnsupportedImpact {
    pub sheet: String, pub cell_ref: String, pub formula: String, pub reason: String, pub affected_dependents: Vec<(String, String)>
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct FormulaInconsistency { pub sheet: String, pub cell_ref: String, pub formula: Option<String>, pub expected_formula: String, pub region: String }

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SumCheckIssue { pub sheet: String, pub cell_ref: String, pub formula: String, pub kind: String, pub detail: String }

#[derive(Debug, Clone, Default)]
pub struct AuditReport {
    pub stale_mismatches: Vec<StaleMismatch>, pub missing_caches: Vec<AuditCell>, pub error_values: Vec<AuditCell>, pub external_links: Vec<ExternalLinkIssue>,
    pub unresolved_refs: Vec<AuditCell>, pub unsupported_impacts: Vec<UnsupportedImpact>, pub formula_inconsistencies: Vec<FormulaInconsistency>,
    pub sum_checks: Vec<SumCheckIssue>, pub cycles: Vec<AuditCell>, pub blank_divisors: Vec<AuditCell>, pub summary: String
}

type CellKey = (String, CellRef);

/// Bidirectional formula dependency graph shared across `precedents`, `dependents`, `trace`, `audit`, and `compare`.
pub(crate) struct FormulaGraph {
    pub formulas: BTreeMap<CellKey, String>, pub asts: HashMap<CellKey, Expr>, pub forward: HashMap<CellKey, BTreeSet<CellKey>>,
    pub reverse: HashMap<CellKey, BTreeSet<CellKey>>, pub external_refs: Vec<ExternalLinkIssue>, pub unresolved_refs: Vec<AuditCell>
}

impl FormulaGraph {
    pub(crate) fn build(wb: &Workbook) -> Result<Self> {
        let formula_cells = wb.collect_formula_cells()?;
        let tables = wb.tables()?;
        let sheet_set: HashSet<String> = wb.sheet_names().into_iter().collect();
        let mut g = Self { formulas: BTreeMap::new(), asts: HashMap::new(), forward: HashMap::new(), reverse: HashMap::new(), external_refs: Vec::new(),
            unresolved_refs: Vec::new() };
        for (sheet, coord, formula) in formula_cells {
            let key = (sheet.clone(), coord);
            g.formulas.insert(key.clone(), formula.clone());
            if let Ok(ast) = parse_formula(&formula) {
                let mut preds = HashSet::new();
                let mut visiting = HashSet::new();
                collect_expr_deps(wb, &ast, &sheet, coord, &tables, &mut visiting, &mut preds);
                let pred_set: BTreeSet<CellKey> = preds.into_iter().collect();
                for p in &pred_set { g.reverse.entry(p.clone()).or_default().insert(key.clone()); }
                g.forward.insert(key.clone(), pred_set);
                inspect_ast_links(wb, &ast, &sheet, coord, &formula, &sheet_set, &tables, &mut g.external_refs, &mut g.unresolved_refs);
                g.asts.insert(key, ast);
            }
        }
        Ok(g)
    }

    pub(crate) fn walk(&self, edges: &HashMap<CellKey, BTreeSet<CellKey>>, start: CellKey, recursive: bool) -> Vec<(String, String)> {
        if !recursive { return edges.get(&start).map(|s| s.iter().map(|(sh, c)| (sh.clone(), c.to_a1())).collect()).unwrap_or_default(); }
        let mut visited: BTreeSet<CellKey> = BTreeSet::new();
        let mut stack = vec![start];
        while let Some(cur) = stack.pop() {
            if let Some(nexts) = edges.get(&cur) { for n in nexts { if visited.insert(n.clone()) { stack.push(n.clone()); } } }
        }
        visited.into_iter().map(|(sh, c)| (sh, c.to_a1())).collect()
    }

    #[allow(clippy::too_many_arguments)]
    pub(crate) fn trace_node_bounded(
        &self, wb: &Workbook, key: &CellKey, depth: usize, max_depth: usize, max_nodes: Option<usize>, max_links: Option<usize>, nodes: &mut usize,
        links: &mut usize, reverse: bool, path: &mut HashSet<CellKey>) -> Result<TraceNode> {
        *nodes += 1;
        let info = wb.get_cell_by_ref(&key.0, key.1)?;
        let formula = self.formulas.get(key).cloned().or(info.formula);
        let unresolved_volatile = formula.as_deref().is_some_and(|f| {
            let u = f.to_ascii_uppercase();
            u.contains("INDIRECT(") || u.contains("OFFSET(")
        });
        let edges = if reverse { self.reverse.get(key) } else { self.forward.get(key) };
        let mut children = Vec::new();
        let mut truncated = unresolved_volatile;
        if let Some(pset) = edges {
            if !pset.is_empty() {
                if depth >= max_depth || max_nodes.is_some_and(|m| *nodes >= m) || max_links.is_some_and(|m| *links >= m) || !path.insert(key.clone()) {
                    truncated = true;
                } else {
                    for p in pset {
                        if max_nodes.is_some_and(|m| *nodes >= m) || max_links.is_some_and(|m| *links >= m) { truncated = true; break; }
                        *links += 1;
                        let child = self.trace_node_bounded(wb, p, depth + 1, max_depth, max_nodes, max_links, nodes, links, reverse, path)?;
                        if child.truncated { truncated = true; }
                        children.push(child);
                    }
                    path.remove(key);
                }
            }
        }
        Ok(TraceNode { sheet: key.0.clone(), cell_ref: key.1.to_a1(), value: info.value.as_display_string(), formula, precedents: children, truncated,
            unresolved_volatile })
    }
}

fn inspect_ast_links(
    wb: &Workbook, expr: &Expr, sheet: &str, coord: CellRef, formula: &str, sheet_set: &HashSet<String>, tables: &[TableMeta],
    ext_out: &mut Vec<ExternalLinkIssue>, unres_out: &mut Vec<AuditCell>) {
    match expr {
        Expr::ExternalRef { book, sheet: sh, target } => {
            let tgt = match sh { Some(s) => format!("[{book}]{s}!{target}"), None => format!("[{book}]{target}") };
            ext_out.push(ExternalLinkIssue { source: format!("{sheet}!{}", coord.to_a1()), target: tgt });
        }
        Expr::Error(e) if matches!(e.as_str(), "#REF!" | "#NAME?") => {
            unres_out.push(AuditCell { sheet: sheet.into(), cell_ref: coord.to_a1(), formula: Some(formula.into()), detail: format!("formula contains {e}") });
        }
        Expr::Cell { sheet: Some(s), .. } | Expr::Range { sheet: Some(s), .. } | Expr::ColRange { sheet: Some(s), .. } if !sheet_set.contains(s) => {
            unres_out.push(AuditCell { sheet: sheet.into(), cell_ref: coord.to_a1(), formula: Some(formula.into()), detail: format!("unknown sheet '{s}'") });
        }
        Expr::Name(name) if wb.resolve_defined_name(name, sheet).is_none() => {
            unres_out.push(AuditCell { sheet: sheet.into(), cell_ref: coord.to_a1(), formula: Some(formula.into()), detail: format!("unresolved name '{name}'")
            });
        }
        Expr::TableRef { table, column, .. } => {
            let meta = match table {
                Some(n) => tables.iter().find(|t| t.name.eq_ignore_ascii_case(n) || t.display_name.eq_ignore_ascii_case(n)),
                None => tables.iter().find(|t| {
                    t.sheet_name == sheet && coord.row >= t.first_data_row() && coord.row <= t.last_data_row() && coord.col >= t.range.start.col
                        && coord.col <= t.range.end.col
                }),
            };
            if meta.is_none() || meta.is_some_and(|m| m.col_index(column).is_err()) {
                unres_out.push(AuditCell { sheet: sheet.into(), cell_ref: coord.to_a1(), formula: Some(formula.into()),
                    detail: format!("unresolved table column '{column}'") });
            }
        }
        Expr::Unary { expr, .. } => inspect_ast_links(wb, expr, sheet, coord, formula, sheet_set, tables, ext_out, unres_out),
        Expr::Binary { left, right, .. } => {
            inspect_ast_links(wb, left, sheet, coord, formula, sheet_set, tables, ext_out, unres_out);
            inspect_ast_links(wb, right, sheet, coord, formula, sheet_set, tables, ext_out, unres_out);
        }
        Expr::Call { args, .. } => { for a in args { inspect_ast_links(wb, a, sheet, coord, formula, sheet_set, tables, ext_out, unres_out); } }
        _ => {}
    }
}

fn cell_as_number(val: &CellValue, date_1904: bool) -> Option<f64> {
    match val {
        CellValue::Number(n) => Some(*n), CellValue::Date { year, month, day } => Some(date::ymdhms_to_serial(*year, *month, *day, 0, 0, 0, date_1904)),
        CellValue::DateTime { year, month, day, hour, minute, second } => Some(date::ymdhms_to_serial(*year, *month, *day, *hour, *minute, *second, date_1904)),
        _ => None
    }
}

pub(crate) fn values_match(cached: &CellValue, computed: &CellValue, date_1904: bool) -> (bool, Option<f64>) {
    if let (Some(a), Some(b)) = (cell_as_number(cached, date_1904), cell_as_number(computed, date_1904)) {
        let delta = b - a;
        let tol = 1e-9 * a.abs().max(b.abs()).max(1.0);
        return (delta.abs() <= tol, Some(delta));
    }
    (cached == computed, None)
}

#[allow(clippy::too_many_arguments)]
fn scan_inconsistency_run(
    wb: &Workbook, graph: &FormulaGraph, sheet: &str, is_row: bool, fixed: u32, mut run: &[u32], seen: &mut HashSet<CellKey>,
    out: &mut Vec<FormulaInconsistency>) -> Result<()> {
    let cell_at = |v: u32| if is_row { CellRef { row: fixed, col: v } } else { CellRef { row: v, col: fixed } };
    while let Some(&first) = run.first() {
        let c = cell_at(first);
        if graph.formulas.contains_key(&(sheet.to_string(), c)) { break; }
        if matches!(wb.get_cell_by_ref(sheet, c)?.value, CellValue::Text(_)) { run = &run[1..]; } else { break; }
    }
    while let Some(&last) = run.last() {
        let c = cell_at(last);
        if graph.formulas.get(&(sheet.to_string(), c)).is_some_and(|s| is_sum_like_formula(s)) { run = &run[..run.len() - 1]; } else { break; }
    }
    if run.len() < 3 { return Ok(()); }
    let v0 = run[0];
    let shift = |txt: &str, d: i64| if is_row { shift_a1_formula(txt, 0, d) } else { shift_a1_formula(txt, d, 0) };
    let mut counts: HashMap<String, usize> = HashMap::new();
    let mut run_formulas: Vec<(u32, Option<String>, Option<String>)> = Vec::with_capacity(run.len());
    for &v in run {
        let f = graph.formulas.get(&(sheet.to_string(), cell_at(v))).cloned();
        let norm = f.as_deref().map(|txt| shift(txt, v0 as i64 - v as i64));
        if let Some(ref nf) = norm { *counts.entry(nf.clone()).or_insert(0) += 1; }
        run_formulas.push((v, f, norm));
    }
    if let Some((dominant, &dom_count)) = counts.iter().max_by_key(|(_, c)| **c) {
        if dom_count >= 2 && dom_count * 2 >= run.len() && dom_count < run.len() {
            let last = *run.last().unwrap();
            let region = if is_row { format!("{}{}:{}{}", CellRef::col_letters(v0), fixed, CellRef::col_letters(last), fixed) }
            else { format!("{}{}:{}{}", CellRef::col_letters(fixed), v0, CellRef::col_letters(fixed), last) };
            for (v, f, norm) in run_formulas {
                if norm.as_deref() == Some(dominant.as_str()) { continue; }
                let coord = cell_at(v);
                if !seen.insert((sheet.to_string(), coord)) { continue; }
                let expected = shift(dominant, v as i64 - v0 as i64);
                out.push(FormulaInconsistency { sheet: sheet.to_string(), cell_ref: coord.to_a1(), formula: f, expected_formula: expected,
                    region: region.clone() });
            }
        }
    }
    Ok(())
}

fn detect_formula_inconsistencies(wb: &Workbook, graph: &FormulaGraph) -> Result<Vec<FormulaInconsistency>> {
    let mut out = Vec::new();
    let mut seen: HashSet<CellKey> = HashSet::new();
    for sheet in wb.sheet_names() {
        let mut by_col: BTreeMap<u32, Vec<u32>> = BTreeMap::new();
        let mut by_row: BTreeMap<u32, Vec<u32>> = BTreeMap::new();
        for c in wb.occupied_cells(&sheet)? {
            by_col.entry(c.col).or_default().push(c.row);
            by_row.entry(c.row).or_default().push(c.col);
        }
        for (is_row, grouped) in [(false, by_col), (true, by_row)] {
            for (fixed, mut axis) in grouped {
                axis.sort_unstable();
                let mut i = 0;
                while i < axis.len() {
                    let start = i;
                    while i + 1 < axis.len() && axis[i + 1] == axis[i] + 1 { i += 1; }
                    scan_inconsistency_run(wb, graph, &sheet, is_row, fixed, &axis[start..=i], &mut seen, &mut out)?;
                    i += 1;
                }
            }
        }
    }
    Ok(out)
}

fn collect_expr_cells(expr: &Expr, current_sheet: &str, out: &mut Vec<CellKey>) {
    match expr {
        Expr::Cell { sheet, coord } => out.push((sheet.as_deref().unwrap_or(current_sheet).to_string(), *coord)),
        Expr::Unary { expr, .. } => collect_expr_cells(expr, current_sheet, out),
        Expr::Binary { left, right, .. } => {
            collect_expr_cells(left, current_sheet, out);
            collect_expr_cells(right, current_sheet, out);
        }
        Expr::Call { args, .. } => { for a in args { collect_expr_cells(a, current_sheet, out); } }
        _ => {}
    }
}

fn divisor_cell(wb: &Workbook, expr: &Expr, current_sheet: &str) -> Option<CellKey> {
    match expr {
        Expr::Unary { expr, .. } => divisor_cell(wb, expr, current_sheet),
        Expr::Cell { sheet, coord } => Some((sheet.as_deref().unwrap_or(current_sheet).to_string(), *coord)),
        Expr::Name(name) => {
            wb.resolve_defined_name(name, current_sheet).and_then(|f| parse_formula(&f).ok()).and_then(|ast| divisor_cell(wb, &ast, current_sheet))
        }
        _ => None,
    }
}

fn is_blank_cell(wb: &Workbook, snap: &EvalSnapshot, sheet: &str, coord: CellRef) -> bool {
    if let Some(val) = snap.values.get(&(sheet.to_string(), coord)) { return matches!(val, EvalValue::Empty); }
    wb.get_cell_by_ref(sheet, coord).is_ok_and(|info| info.formula.is_none() && matches!(info.value, CellValue::Empty))
}

#[allow(clippy::too_many_arguments)]
fn check_blank_div_expr(
    wb: &Workbook, snap: &EvalSnapshot, expr: &Expr, sheet: &str, coord: CellRef, formula: &str, guarded: &[CellKey], seen: &mut HashSet<(CellKey, CellKey)>,
    out: &mut Vec<AuditCell>) {
    match expr {
        Expr::Binary { op: BinOp::Div, left, right } => {
            if let Some(div_key) = divisor_cell(wb, right, sheet) {
                if !guarded.contains(&div_key) && is_blank_cell(wb, snap, &div_key.0, div_key.1) && seen.insert(((sheet.to_string(), coord), div_key.clone())) {
                    let target = if div_key.0 == sheet { div_key.1.to_a1() } else { format!("{}!{}", div_key.0, div_key.1.to_a1()) };
                    out.push(AuditCell { sheet: sheet.into(), cell_ref: coord.to_a1(), formula: Some(formula.into()),
                        detail: format!("divides by blank cell {target}") });
                }
            }
            check_blank_div_expr(wb, snap, left, sheet, coord, formula, guarded, seen, out);
            check_blank_div_expr(wb, snap, right, sheet, coord, formula, guarded, seen, out);
        }
        Expr::Binary { left, right, .. } => {
            check_blank_div_expr(wb, snap, left, sheet, coord, formula, guarded, seen, out);
            check_blank_div_expr(wb, snap, right, sheet, coord, formula, guarded, seen, out);
        }
        Expr::Unary { expr, .. } => check_blank_div_expr(wb, snap, expr, sheet, coord, formula, guarded, seen, out),
        Expr::Call { name, args } if name == "IF" && args.len() >= 2 => {
            check_blank_div_expr(wb, snap, &args[0], sheet, coord, formula, guarded, seen, out);
            let mut branch_guarded = guarded.to_vec();
            collect_expr_cells(&args[0], sheet, &mut branch_guarded);
            for a in &args[1..] { check_blank_div_expr(wb, snap, a, sheet, coord, formula, &branch_guarded, seen, out); }
        }
        Expr::Call { args, .. } => { for a in args { check_blank_div_expr(wb, snap, a, sheet, coord, formula, guarded, seen, out); } }
        _ => {}
    }
}

fn collect_blank_divisors(wb: &Workbook, graph: &FormulaGraph, snap: &EvalSnapshot) -> Vec<AuditCell> {
    let mut out = Vec::new();
    let mut seen: HashSet<(CellKey, CellKey)> = HashSet::new();
    for (key, formula) in &graph.formulas {
        if let Some(ast) = graph.asts.get(key) { check_blank_div_expr(wb, snap, ast, &key.0, key.1, formula, &[], &mut seen, &mut out); }
    }
    out
}

fn collect_sum_checks(wb: &Workbook, graph: &FormulaGraph) -> Result<Vec<SumCheckIssue>> {
    let mut out = Vec::new();
    for ((sheet, coord), ast) in &graph.asts {
        let formula = &graph.formulas[&(sheet.clone(), *coord)];
        check_sum_expr(wb, graph, ast, sheet, *coord, formula, &mut out)?;
    }
    Ok(out)
}

fn is_sum_like_formula(f: &str) -> bool { let u = f.to_ascii_uppercase(); u.contains("SUM(") || u.contains("SUBTOTAL(") }

fn check_sum_expr(wb: &Workbook, graph: &FormulaGraph, expr: &Expr, sheet: &str, coord: CellRef, formula: &str, out: &mut Vec<SumCheckIssue>) -> Result<()> {
    match expr {
        Expr::Call { name, args } => {
            if name == "SUM" {
                for arg in args {
                    if let Expr::Range { sheet: s_opt, range } = arg {
                        let s = s_opt.as_deref().unwrap_or(sheet);
                        // 1. Check for double-counted subtotals inside the SUM range.
                        for r in range.start.row..=range.end.row {
                            for c in range.start.col..=range.end.col {
                                let k = (s.to_string(), CellRef { row: r, col: c });
                                if let Some(sub_f) = graph.formulas.get(&k) {
                                    if is_sum_like_formula(sub_f) {
                                        out.push(SumCheckIssue { sheet: sheet.into(), cell_ref: coord.to_a1(), formula: formula.into(),
                                            kind: "double_counted_subtotal".into(),
                                            detail: format!("range {} includes subtotal cell {} ({sub_f})", range.to_a1(), k.1.to_a1()) });
                                    }
                                }
                            }
                        }
                        // 2. Check for omitted immediately adjacent numeric cell along a single-column or single-row SUM.
                        let mut neighbors = Vec::new();
                        if range.start.col == range.end.col && range.end.row > range.start.row {
                            if range.start.row > 1 { neighbors.push(CellRef { row: range.start.row - 1, col: range.start.col }); }
                            neighbors.push(CellRef { row: range.end.row + 1, col: range.start.col });
                        } else if range.start.row == range.end.row && range.end.col > range.start.col {
                            if range.start.col > 1 { neighbors.push(CellRef { row: range.start.row, col: range.start.col - 1 }); }
                            neighbors.push(CellRef { row: range.start.row, col: range.end.col + 1 });
                        }
                        for nb in neighbors {
                            if s == sheet && nb == coord { continue; }
                            if graph.formulas.get(&(s.to_string(), nb)).is_some_and(|f| is_sum_like_formula(f)) { continue; }
                            if let Ok(info) = wb.get_cell_by_ref(s, nb) {
                                if matches!(info.value, CellValue::Number(_)) {
                                    out.push(SumCheckIssue { sheet: sheet.into(), cell_ref: coord.to_a1(), formula: formula.into(),
                                        kind: "omitted_adjacent".into(),
                                        detail: format!("adjacent numeric cell {} is outside SUM range {}", nb.to_a1(), range.to_a1()) });
                                }
                            }
                        }
                    }
                }
            }
            for a in args { check_sum_expr(wb, graph, a, sheet, coord, formula, out)?; }
        }
        Expr::Unary { expr, .. } => check_sum_expr(wb, graph, expr, sheet, coord, formula, out)?,
        Expr::Binary { left, right, .. } => {
            check_sum_expr(wb, graph, left, sheet, coord, formula, out)?;
            check_sum_expr(wb, graph, right, sheet, coord, formula, out)?;
        }
        _ => {}
    }
    Ok(())
}

impl Workbook {
    /// Return formula cells depending on `(sheet_name, a1)` (recursively by default).
    pub fn dependents(&self, sheet_name: &str, a1: &str) -> Result<Vec<(String, String)>> { self.dependents_ex(sheet_name, a1, true) }

    /// Return formula cells depending on `(sheet_name, a1)`, optionally direct-only (`recursive=false`).
    pub fn dependents_ex(&self, sheet_name: &str, a1: &str, recursive: bool) -> Result<Vec<(String, String)>> {
        let target = CellRef::parse(a1)?;
        let graph = FormulaGraph::build(self)?;
        Ok(graph.walk(&graph.reverse, (sheet_name.to_string(), target), recursive))
    }

    /// Return input cells referenced by `(sheet_name, a1)` (`recursive=true` for indirect precedents too).
    pub fn precedents(&self, sheet_name: &str, a1: &str, recursive: bool) -> Result<Vec<(String, String)>> {
        let target = CellRef::parse(a1)?;
        let graph = FormulaGraph::build(self)?;
        Ok(graph.walk(&graph.forward, (sheet_name.to_string(), target), recursive))
    }

    /// Trace calculation inputs recursively across sheets up to `max_depth`.
    pub fn trace(&self, sheet_name: &str, a1: &str, max_depth: usize) -> Result<TraceNode> {
        self.trace_ex(sheet_name, a1, "precedents", max_depth, None, None)
    }

    /// Bounded trace supporting `direction` (`"precedents"` or `"dependents"`), range roots (`"A1:B10"`),
    /// node/link budgets, and `unresolved_volatile` detection for `INDIRECT`/`OFFSET`.
    pub fn trace_ex(
        &self, sheet_name: &str, ref_a1: &str, direction: &str, max_depth: usize, max_nodes: Option<usize>, max_links: Option<usize>) -> Result<TraceNode> {
        let reverse = match direction {
            "precedents" => false, "dependents" => true,
            other => return Err(crate::error::OxlError::InvalidRef(format!("invalid trace direction '{other}' (expected 'precedents' or 'dependents')")))
        };
        let graph = FormulaGraph::build(self)?;
        if !ref_a1.contains(':') {
            let target = CellRef::parse(ref_a1)?;
            let mut path = HashSet::new();
            let mut nodes = 0usize;
            let mut links = 0usize;
            return graph.trace_node_bounded(
                self, &(sheet_name.to_string(), target), 0, max_depth, max_nodes, max_links, &mut nodes, &mut links, reverse, &mut path);
        }
        let range = crate::coord::RangeRef::parse(ref_a1)?;
        let mut nodes = 0usize;
        let mut links = 0usize;
        let mut children = Vec::new();
        let mut truncated = false;
        let mut unresolved_volatile = false;
        'outer: for r in range.start.row..=range.end.row {
            for c in range.start.col..=range.end.col {
                if max_nodes.is_some_and(|m| nodes >= m) || max_links.is_some_and(|m| links >= m) { truncated = true; break 'outer; }
                let mut path = HashSet::new();
                let child = graph.trace_node_bounded(
                    self, &(sheet_name.to_string(), CellRef { row: r, col: c }), 0, max_depth, max_nodes, max_links, &mut nodes, &mut links, reverse, &mut path
                )?;
                if child.truncated { truncated = true; }
                if child.unresolved_volatile { unresolved_volatile = true; }
                children.push(child);
            }
        }
        Ok(TraceNode { sheet: sheet_name.to_string(), cell_ref: range.to_a1(), value: None, formula: None, precedents: children, truncated, unresolved_volatile
        })
    }

    /// Perform a comprehensive, non-destructive audit of cached vs. recomputed values, errors,
    /// external links, unresolved references, unsupported formula impacts, overwritten formulas, and sum checks.
    pub fn audit(&self) -> Result<AuditReport> {
        let graph = FormulaGraph::build(self)?;
        let snap = calc::evaluate_all(self)?;
        let date_1904 = self.is_date_1904();
        let mut report = AuditReport::default();

        // External link parts + formula external refs
        for part in self.part_names() {
            if part.starts_with("xl/externalLinks/") && part.ends_with(".xml") {
                report.external_links.push(ExternalLinkIssue { source: "package".into(), target: part });
            }
        }
        report.external_links.extend(graph.external_refs.iter().cloned());
        report.unresolved_refs.extend(graph.unresolved_refs.iter().cloned());

        // Scan literal error cells across all sheets
        let mut seen_errors: HashSet<CellKey> = HashSet::new();
        for sheet in self.sheet_names() {
            for coord in self.occupied_cells(&sheet)? {
                let info = self.get_cell_by_ref(&sheet, coord)?;
                if let CellValue::Error(ref e) = info.value {
                    if seen_errors.insert((sheet.clone(), coord)) {
                        report.error_values.push(AuditCell { sheet: sheet.clone(), cell_ref: coord.to_a1(), formula: info.formula.clone(), detail: e.clone() });
                        if matches!(e.as_str(), "#REF!" | "#NAME?") && !report.unresolved_refs.iter().any(|u| u.sheet == sheet && u.cell_ref == coord.to_a1()) {
                            report.unresolved_refs.push(AuditCell { sheet: sheet.clone(), cell_ref: coord.to_a1(), formula: info.formula, detail: e.clone() });
                        }
                    }
                }
            }
        }

        // Compare cached values vs. recomputed values for all formula cells
        let unsup_set: HashSet<CellKey> = snap.unsupported.iter().map(|(s, c, _)| (s.clone(), *c)).collect();
        for ((sheet, coord), formula) in &graph.formulas {
            let info = self.get_cell_by_ref(sheet, *coord)?;
            let computed = snap.values.get(&(sheet.clone(), *coord));
            if info.cached.is_none() {
                report.missing_caches.push(AuditCell { sheet: sheet.clone(), cell_ref: coord.to_a1(), formula: Some(formula.clone()),
                    detail: "missing cached <v> value".into() });
            }
            if let Some(EvalValue::Error(err)) = computed {
                if seen_errors.insert((sheet.clone(), *coord)) {
                    report.error_values.push(AuditCell { sheet: sheet.clone(), cell_ref: coord.to_a1(), formula: Some(formula.clone()), detail: err.clone() });
                }
                if matches!(err.as_str(), "#REF!" | "#NAME?") && !report.unresolved_refs.iter().any(|u| u.sheet == *sheet && u.cell_ref == coord.to_a1()) {
                    report.unresolved_refs.push(AuditCell { sheet: sheet.clone(), cell_ref: coord.to_a1(), formula: Some(formula.clone()), detail: err.clone()
                    });
                }
            }
            if let (Some(cached_val), Some(comp_val)) = (&info.cached, computed.and_then(EvalValue::to_cell_value)) {
                let (ok, delta) = values_match(cached_val, &comp_val, date_1904);
                if !ok {
                    report.stale_mismatches.push(StaleMismatch { sheet: sheet.clone(), cell_ref: coord.to_a1(), formula: formula.clone(),
                        cached: cached_val.as_display_string(), computed: comp_val.as_display_string(), delta });
                }
            }
        }

        // Unsupported formula roots + transitive downstream impact
        for (sheet, coord, reason) in &snap.unsupported {
            let key = (sheet.clone(), *coord);
            let inherited = graph.forward.get(&key).is_some_and(|ps| ps.iter().any(|p| unsup_set.contains(p)));
            if inherited { continue; }
            let affected = graph.walk(&graph.reverse, key.clone(), true);
            let formula = graph.formulas.get(&key).cloned().unwrap_or_default();
            report.unsupported_impacts.push(UnsupportedImpact { sheet: sheet.clone(), cell_ref: coord.to_a1(), formula, reason: reason.clone(),
                affected_dependents: affected });
        }

        for (sheet, coord) in &snap.cycles {
            let formula = graph.formulas.get(&(sheet.clone(), *coord)).cloned();
            report.cycles.push(AuditCell { sheet: sheet.clone(), cell_ref: coord.to_a1(), formula, detail: "circular formula reference detected".into() });
        }

        report.formula_inconsistencies = detect_formula_inconsistencies(self, &graph)?;
        report.sum_checks = collect_sum_checks(self, &graph)?;
        report.blank_divisors = collect_blank_divisors(self, &graph, &snap);

        let mut parts = Vec::new();
        for (label, n) in [
            ("stale", report.stale_mismatches.len()), ("missing_cache", report.missing_caches.len()), ("errors", report.error_values.len()),
            ("external_links", report.external_links.len()), ("unresolved", report.unresolved_refs.len()), ("unsupported", report.unsupported_impacts.len()),
            ("inconsistencies", report.formula_inconsistencies.len()), ("sum_checks", report.sum_checks.len()), ("cycles", report.cycles.len()),
            ("blank_divisors", report.blank_divisors.len()),
        ] { if n > 0 { parts.push(format!("{n} {label}")); } }
        report.summary = if parts.is_empty() { "No audit issues".into() } else { parts.join(", ") };
        Ok(report)
    }
}

//! Streaming worksheet scanner (`quick-xml`) for large workbooks: exact statistics,
//! column/range slices, Rust-side filtering & aggregation with cell provenance, table/header detection,
//! and bounded preview grids without materializing full-sheet DOM trees.

use crate::coord::{CellRef, RangeRef};
use crate::date::{self, DateFormatKind, StyleDateMap};
use crate::error::{OxlError, Result};
use crate::workbook::{CellValue, Workbook};
use quick_xml::Reader;
use quick_xml::events::Event;
use std::collections::{BTreeMap, HashMap};

#[derive(Debug, Clone, PartialEq)]
pub struct ColumnStats {
    pub col: u32, pub col_letter: String, pub header: Option<String>, pub count: usize, pub numeric_count: usize, pub sum: Option<f64>, pub min: Option<f64>,
    pub max: Option<f64>
}

#[derive(Debug, Clone, PartialEq)]
pub struct SheetStats {
    pub sheet: String, pub rows: u32, pub cols: u32, pub non_empty_cells: usize, pub formula_cells: usize, pub dimension: Option<String>,
    pub columns: Vec<ColumnStats>
}

#[derive(Debug, Clone, PartialEq)]
pub struct ColumnSliceRow { pub row: u32, pub values: Vec<CellValue>, pub refs: Vec<String> }

#[derive(Debug, Clone, PartialEq)]
pub struct ColumnSlice { pub sheet: String, pub columns: Vec<String>, pub total_rows: usize, pub rows: Vec<ColumnSliceRow> }

#[derive(Debug, Clone, PartialEq)]
pub struct QueryFilter { pub column: String, pub op: String, pub value: CellValue }

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct QueryAgg { pub column: String, pub op: String, pub alias: Option<String> }

#[derive(Debug, Clone, Default)]
pub struct QueryOptions {
    pub region: Option<String>, pub select: Vec<String>, pub filters: Vec<QueryFilter>, pub group_by: Vec<String>, pub aggs: Vec<QueryAgg>,
    pub limit: Option<usize>, pub offset: usize
}

#[derive(Debug, Clone, PartialEq)]
pub struct QueryRow { pub row: Option<u32>, pub values: Vec<CellValue>, pub refs: Vec<String> }

#[derive(Debug, Clone, PartialEq)]
pub struct QueryResult { pub sheet: String, pub columns: Vec<String>, pub total_matched: usize, pub truncated: bool, pub rows: Vec<QueryRow> }

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct DetectedTable {
    pub ref_a1: String, pub header_row: u32, pub headers: Vec<String>, pub row_count: usize, pub col_count: usize, pub repeated_header_rows: Vec<u32>
}

#[derive(Debug, Clone, PartialEq)]
pub struct PreviewGrid {
    pub sheet: String, pub target_ref: String, pub total_rows: u32, pub total_cols: u32, pub truncated: bool, pub start_row: u32, pub start_col: u32,
    pub rows: Vec<Vec<(String, CellValue, Option<String>)>>
}

// ---------------------------------------------------------------------------
// Single `quick-xml` Streaming Scanner (SST + Worksheet Rows)
// ---------------------------------------------------------------------------

fn stream_sst(raw: &[u8]) -> Result<Vec<String>> {
    let mut reader = Reader::from_reader(raw);
    let mut buf = Vec::new();
    let mut out = Vec::new();
    let (mut in_si, mut in_t, mut cur) = (false, false, String::new());
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                b"si" => {
                    in_si = true;
                    cur.clear();
                }
                b"t" if in_si => { in_t = true; }
                _ => {}
            },
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                b"t" => { in_t = false; }
                b"si" => {
                    in_si = false;
                    out.push(std::mem::take(&mut cur));
                }
                _ => {}
            },
            Ok(Event::Text(e)) if in_t => { cur.push_str(&e.unescape().unwrap_or_default()); }
            Ok(Event::CData(e)) if in_t => { cur.push_str(&String::from_utf8_lossy(&e)); }
            Ok(Event::Eof) => break,
            Err(e) => return Err(OxlError::Xml(e.to_string())),
            _ => {}
        }
        buf.clear();
    }
    Ok(out)
}

fn decode_stream_cell(t_attr: &str, style: Option<u32>, v: &str, inline: &str, sst: &[String], styles: &StyleDateMap, date_1904: bool) -> CellValue {
    match t_attr {
        "s" => v.trim().parse::<usize>().ok().and_then(|i| sst.get(i)).map(|s| CellValue::Text(s.clone())).unwrap_or(CellValue::Empty),
        "inlineStr" => CellValue::Text(inline.to_string()),
        "str" => CellValue::Text(v.to_string()),
        "b" => CellValue::Bool(v.trim() == "1" || v.trim().eq_ignore_ascii_case("true")),
        "e" => CellValue::Error(v.to_string()),
        _ => {
            if v.trim().is_empty() { return CellValue::Empty; }
            match v.trim().parse::<f64>() {
                Ok(n) => {
                    if let Some(kind) = style.and_then(|s| styles.date_kind(s)) {
                        if let Some((y, m, d, hh, mm, ss)) = date::serial_to_ymdhms(n, date_1904) {
                            return match kind {
                                DateFormatKind::DateOnly => CellValue::Date { year: y, month: m, day: d },
                                DateFormatKind::DateTime => CellValue::DateTime { year: y, month: m, day: d, hour: hh, minute: mm, second: ss },
                            };
                        }
                    }
                    CellValue::Number(n)
                }
                Err(_) => CellValue::Text(v.to_string()),
            }
        }
    }
}

struct StreamCell { col: u32, value: CellValue, formula: Option<String> }

fn stream_sheet_rows<F>(sheet_xml: &[u8], sst: &[String], styles: &StyleDateMap, date_1904: bool, mut on_row: F) -> Result<()> where
    F: FnMut(u32, &[StreamCell]) {
    let mut reader = Reader::from_reader(sheet_xml);
    let mut buf = Vec::new();
    let (mut cur_row, mut next_col) = (0u32, 1u32);
    let mut row_cells: Vec<StreamCell> = Vec::new();
    let (mut in_c, mut in_v, mut in_f, mut in_is, mut in_t) = (false, false, false, false, false);
    let (mut c_col, mut c_t, mut c_style) = (0u32, String::new(), None::<u32>);
    let (mut c_v, mut c_f, mut c_is, mut c_has_f) = (String::new(), String::new(), String::new(), false);

    let flush_cell = |cells: &mut Vec<StreamCell>, col: u32, t: &str, style: Option<u32>, v: &str, f: &str, is: &str, has_f: bool| {
        let val = decode_stream_cell(t, style, v, is, sst, styles, date_1904);
        let formula = if has_f { Some(if f.is_empty() { String::new() } else { format!("={f}") }) } else { None };
        if val != CellValue::Empty || formula.is_some() { cells.push(StreamCell { col, value: val, formula }); }
    };

    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(e)) => match e.local_name().as_ref() {
                b"row" => {
                    cur_row = e.attributes().flatten().find(|a| a.key.as_ref() == b"r").and_then(|a| a.unescape_value().ok())
                        .and_then(|s| s.parse::<u32>().ok()).unwrap_or(cur_row + 1);
                    next_col = 1;
                    row_cells.clear();
                }
                b"c" => {
                    in_c = true;
                    c_t.clear();
                    c_style = None;
                    c_v.clear();
                    c_f.clear();
                    c_is.clear();
                    c_has_f = false;
                    let mut parsed_col = None;
                    for a in e.attributes().flatten() {
                        match a.key.as_ref() {
                            b"r" => { if let Ok(s) = a.unescape_value() { if let Ok(cr) = CellRef::parse(&s) { parsed_col = Some(cr.col); } } }
                            b"t" => { if let Ok(s) = a.unescape_value() { c_t = s.into_owned(); } }
                            b"s" => { if let Ok(s) = a.unescape_value() { c_style = s.parse::<u32>().ok(); } } _ => {}
                        }
                    }
                    c_col = parsed_col.unwrap_or(next_col);
                    next_col = c_col + 1;
                }
                b"v" if in_c => { in_v = true; }
                b"f" if in_c => {
                    in_f = true;
                    c_has_f = true;
                }
                b"is" if in_c => { in_is = true; }
                b"t" if in_is => { in_t = true; }
                _ => {}
            },
            Ok(Event::Empty(e)) => match e.local_name().as_ref() { b"f" if in_c => { c_has_f = true; } _ => {} },
            Ok(Event::Text(e)) => {
                if in_v { c_v.push_str(&e.unescape().unwrap_or_default()); }
                else if in_f { c_f.push_str(&e.unescape().unwrap_or_default()); }
                else if in_t { c_is.push_str(&e.unescape().unwrap_or_default()); }
            }
            Ok(Event::CData(e)) => {
                let s = String::from_utf8_lossy(&e);
                if in_v { c_v.push_str(&s); } else if in_f { c_f.push_str(&s); } else if in_t { c_is.push_str(&s); }
            }
            Ok(Event::End(e)) => match e.local_name().as_ref() {
                b"v" => { in_v = false; }
                b"f" => { in_f = false; }
                b"t" => { in_t = false; }
                b"is" => { in_is = false; }
                b"c" if in_c => {
                    in_c = false;
                    flush_cell(&mut row_cells, c_col, &c_t, c_style, &c_v, &c_f, &c_is, c_has_f);
                }
                b"row" => { if !row_cells.is_empty() { on_row(cur_row, &row_cells); } }
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(e) => return Err(OxlError::Xml(e.to_string())),
            _ => {}
        }
        buf.clear();
    }
    Ok(())
}

fn load_stream_context(wb: &Workbook, sheet_name: &str) -> Result<(Vec<u8>, Vec<String>, StyleDateMap, bool)> {
    let (sheet_bytes, sst_bytes, sst_entries, styles, date_1904) = wb.stream_inputs(sheet_name)?;
    let sst = match sst_entries { Some(v) => v, None => match sst_bytes { Some(raw) => stream_sst(&raw)?, None => Vec::new() } };
    Ok((sheet_bytes, sst, styles, date_1904))
}

fn resolve_col_spec(spec: &str, headers: &HashMap<String, u32>) -> Result<(u32, String)> {
    if let Some(&col) = headers.get(&spec.to_lowercase()) { return Ok((col, spec.to_string())); }
    if let Ok(col) = CellRef::parse_col(spec) { return Ok((col, CellRef::col_letters(col))); }
    Err(OxlError::NotFound(format!("column '{spec}' not found")))
}

fn eval_filter(cell: &CellValue, f: &QueryFilter) -> bool {
    match f.op.as_str() {
        "=" | "==" | "eq" => cell.matches_filter(&f.value),
        "!=" | "<>" | "ne" => !cell.matches_filter(&f.value),
        "contains" => match (cell.as_display_string(), f.value.as_display_string()) {
            (Some(a), Some(b)) => a.to_lowercase().contains(&b.to_lowercase()), _ => false
        },
        ">" | "gt" | ">=" | "ge" | "<" | "lt" | "<=" | "le" => match (cell, &f.value) {
            (CellValue::Number(a), CellValue::Number(b)) => match f.op.as_str() {
                ">" | "gt" => a > b, ">=" | "ge" => a >= b, "<" | "lt" => a < b, _ => a <= b
            },
            _ => match (cell.as_display_string(), f.value.as_display_string()) {
                (Some(a), Some(b)) => match f.op.as_str() { ">" | "gt" => a > b, ">=" | "ge" => a >= b, "<" | "lt" => a < b, _ => a <= b }, _ => false
            },
        },
        _ => false,
    }
}

impl Workbook {
    /// Compute exact row/column counts, formula counts, and per-column control sums via streaming XML.
    pub fn sheet_stats(&self, sheet_name: &str) -> Result<SheetStats> {
        let (raw, sst, styles, d1904) = load_stream_context(self, sheet_name)?;
        let (mut min_r, mut max_r, mut min_c, mut max_c) = (u32::MAX, 0u32, u32::MAX, 0u32);
        let (mut non_empty, mut formulas) = (0usize, 0usize);
        let mut cols: BTreeMap<u32, ColumnStats> = BTreeMap::new();
        let mut first_row: Option<u32> = None;

        stream_sheet_rows(&raw, &sst, &styles, d1904, |r, cells| {
            if first_row.is_none() { first_row = Some(r); }
            min_r = min_r.min(r);
            max_r = max_r.max(r);
            for c in cells {
                min_c = min_c.min(c.col);
                max_c = max_c.max(c.col);
                if c.value != CellValue::Empty { non_empty += 1; }
                if c.formula.is_some() { formulas += 1; }
                let entry = cols.entry(c.col).or_insert_with(|| ColumnStats { col: c.col, col_letter: CellRef::col_letters(c.col), header: None, count: 0,
                    numeric_count: 0, sum: None, min: None, max: None });
                if Some(r) == first_row && entry.header.is_none() { if let CellValue::Text(ref s) = c.value { entry.header = Some(s.clone()); } }
                if c.value != CellValue::Empty { entry.count += 1; }
                if let CellValue::Number(n) = c.value {
                    entry.numeric_count += 1;
                    entry.sum = Some(entry.sum.unwrap_or(0.0) + n);
                    entry.min = Some(entry.min.map_or(n, |cur| cur.min(n)));
                    entry.max = Some(entry.max.map_or(n, |cur| cur.max(n)));
                }
            }
        })?;

        let dim =
            if max_r > 0 && max_c > 0 { Some(format!("{}{}:{}{}", CellRef::col_letters(min_c), min_r, CellRef::col_letters(max_c), max_r)) } else { None };
        let rows = if max_r > 0 { max_r - min_r + 1 } else { 0 };
        let col_count = if max_c > 0 { max_c - min_c + 1 } else { 0 };
        Ok(SheetStats { sheet: sheet_name.into(), rows, cols: col_count, non_empty_cells: non_empty, formula_cells: formulas, dimension: dim,
            columns: cols.into_values().collect() })
    }

    /// Stream-read specific columns (by letter like `"B"` or first-row header name) and optional row window.
    pub fn read_columns(&self, sheet_name: &str, cols: &[String], row_start: Option<u32>, row_end: Option<u32>) -> Result<ColumnSlice> {
        let (raw, sst, styles, d1904) = load_stream_context(self, sheet_name)?;
        let mut header_map: HashMap<String, u32> = HashMap::new();
        let mut first_row_seen = false;
        let mut resolved: Vec<(u32, String)> = Vec::new();
        let mut out_rows = Vec::new();
        let mut total_rows = 0usize;
        let mut resolve_err: Option<OxlError> = None;

        stream_sheet_rows(&raw, &sst, &styles, d1904, |r, cells| {
            if resolve_err.is_some() { return; }
            if !first_row_seen {
                first_row_seen = true;
                for c in cells { if let Some(s) = c.value.as_display_string() { header_map.entry(s.to_lowercase()).or_insert(c.col); } }
                for spec in cols {
                    match resolve_col_spec(spec, &header_map) { Ok(pair) => resolved.push(pair), Err(e) => { resolve_err = Some(e); return; } }
                }
            }
            if row_start.is_some_and(|s| r < s) || row_end.is_some_and(|e| r > e) { return; }
            total_rows += 1;
            let mut by_col: HashMap<u32, &CellValue> = HashMap::with_capacity(cells.len());
            for c in cells { by_col.insert(c.col, &c.value); }
            let values = resolved.iter().map(|(col, _)| by_col.get(col).copied().cloned().unwrap_or(CellValue::Empty)).collect();
            let refs = resolved.iter().map(|(col, _)| format!("{sheet_name}!{}{r}", CellRef::col_letters(*col))).collect();
            out_rows.push(ColumnSliceRow { row: r, values, refs });
        })?;
        if let Some(e) = resolve_err { return Err(e); }
        let names = if resolved.is_empty() { cols.to_vec() } else { resolved.into_iter().map(|(_, n)| n).collect() };
        Ok(ColumnSlice { sheet: sheet_name.into(), columns: names, total_rows, rows: out_rows })
    }

    /// Filter, project, and optionally group/aggregate rows directly in Rust with cell-level provenance (`Sheet!C17`).
    pub fn query_sheet(&self, sheet_name: &str, opts: QueryOptions) -> Result<QueryResult> {
        let (raw, sst, styles, d1904) = load_stream_context(self, sheet_name)?;
        let region = match opts.region { Some(ref r) => Some(RangeRef::parse(r)?), None => None };
        let mut header_row: Option<u32> = None;
        let mut col_order: Vec<(u32, String)> = Vec::new();
        let mut header_map: HashMap<String, u32> = HashMap::new();
        let mut matched_rows: Vec<(u32, HashMap<u32, CellValue>)> = Vec::new();

        stream_sheet_rows(&raw, &sst, &styles, d1904, |r, cells| {
            if let Some(reg) = region { if r < reg.start.row || r > reg.end.row { return; } }
            let filtered: Vec<&StreamCell> = cells.iter().filter(|c| region.is_none_or(|reg| c.col >= reg.start.col && c.col <= reg.end.col)).collect();
            if filtered.is_empty() { return; }
            if header_row.is_none() {
                header_row = Some(r);
                for c in &filtered {
                    let name = c.value.as_display_string().filter(|s| !s.is_empty()).unwrap_or_else(|| CellRef::col_letters(c.col));
                    header_map.entry(name.to_lowercase()).or_insert(c.col);
                    col_order.push((c.col, name));
                }
                return;
            }
            let mut map = HashMap::with_capacity(filtered.len());
            for c in filtered { map.insert(c.col, c.value.clone()); }
            matched_rows.push((r, map));
        })?;

        let mut resolved_filters = Vec::with_capacity(opts.filters.len());
        for f in &opts.filters {
            let (col, _) = resolve_col_spec(&f.column, &header_map)?;
            resolved_filters.push((col, f));
        }
        matched_rows.retain(|(_, map)| resolved_filters.iter().all(|(col, f)| eval_filter(map.get(col).unwrap_or(&CellValue::Empty), f)));

        if !opts.group_by.is_empty() || !opts.aggs.is_empty() {
            let grp_cols: Vec<(u32, String)> = opts.group_by.iter().map(|c| resolve_col_spec(c, &header_map)).collect::<Result<_>>()?;
            let agg_cols: Vec<(u32, String, String)> = opts.aggs.iter().map(|a| {
                let (col, name) = resolve_col_spec(&a.column, &header_map)?;
                Ok((col, a.op.to_lowercase(), a.alias.clone().unwrap_or_else(|| format!("{}_{name}", a.op.to_lowercase()))))
            }).collect::<Result<_>>()?;

            let mut groups: BTreeMap<Vec<String>, (Vec<CellValue>, Vec<(u32, HashMap<u32, CellValue>)>)> = BTreeMap::new();
            for (r, map) in matched_rows {
                let kvals: Vec<CellValue> = grp_cols.iter().map(|(c, _)| map.get(c).cloned().unwrap_or(CellValue::Empty)).collect();
                let kstr: Vec<String> = kvals.iter().map(|v| v.as_display_string().unwrap_or_default()).collect();
                groups.entry(kstr).or_insert_with(|| (kvals, Vec::new())).1.push((r, map));
            }
            let mut columns: Vec<String> = grp_cols.iter().map(|(_, n)| n.clone()).collect();
            columns.extend(agg_cols.iter().map(|(_, _, a)| a.clone()));
            let total_matched = groups.len();
            let mut rows = Vec::new();
            for (_, (kvals, items)) in groups.into_iter().skip(opts.offset) {
                if opts.limit.is_some_and(|lim| rows.len() >= lim) { break; }
                let mut vals = kvals;
                for (col, op, _) in &agg_cols {
                    let nums: Vec<f64> = items.iter().filter_map(|(_, m)| match m.get(col) { Some(CellValue::Number(n)) => Some(*n), _ => None }).collect();
                    let v = match op.as_str() {
                        "count" => CellValue::Number(items.iter().filter(|(_, m)| m.get(col).is_some_and(|x| *x != CellValue::Empty)).count() as f64),
                        "sum" => CellValue::Number(nums.iter().sum()),
                        "avg" | "mean" => { if nums.is_empty() { CellValue::Empty } else { CellValue::Number(nums.iter().sum::<f64>() / nums.len() as f64) } }
                        "min" => nums.iter().copied().reduce(f64::min).map_or(CellValue::Empty, CellValue::Number),
                        "max" => nums.iter().copied().reduce(f64::max).map_or(CellValue::Empty, CellValue::Number), _ => CellValue::Empty
                    };
                    vals.push(v);
                }
                let refs = items.iter().take(5).map(|(r, _)| format!("{sheet_name}!row:{r}")).collect();
                rows.push(QueryRow { row: None, values: vals, refs });
            }
            let truncated = opts.offset + rows.len() < total_matched;
            return Ok(QueryResult { sheet: sheet_name.into(), columns, total_matched, truncated, rows });
        }

        let proj: Vec<(u32, String)> =
            if opts.select.is_empty() { col_order } else { opts.select.iter().map(|c| resolve_col_spec(c, &header_map)).collect::<Result<_>>()? };
        let total_matched = matched_rows.len();
        let mut rows = Vec::new();
        for (r, map) in matched_rows.into_iter().skip(opts.offset) {
            if opts.limit.is_some_and(|lim| rows.len() >= lim) { break; }
            let values = proj.iter().map(|(c, _)| map.get(c).cloned().unwrap_or(CellValue::Empty)).collect();
            let refs = proj.iter().map(|(c, _)| format!("{sheet_name}!{}{r}", CellRef::col_letters(*c))).collect();
            rows.push(QueryRow { row: Some(r), values, refs });
        }
        let truncated = opts.offset + rows.len() < total_matched;
        Ok(QueryResult { sheet: sheet_name.into(), columns: proj.into_iter().map(|(_, n)| n).collect(), total_matched, truncated, rows })
    }

    /// Detect contiguous rectangular tables and repeated header rows inside a worksheet via streaming XML.
    pub fn detect_tables(&self, sheet_name: &str) -> Result<Vec<DetectedTable>> {
        let (raw, sst, styles, d1904) = load_stream_context(self, sheet_name)?;
        struct Block { start_r: u32, end_r: u32, min_c: u32, max_c: u32, header_r: u32, headers: Vec<String>, rows: usize, repeated: Vec<u32> }
        let mut done: Vec<Block> = Vec::new();
        let mut active: Vec<Block> = Vec::new();

        stream_sheet_rows(&raw, &sst, &styles, d1904, |r, cells| {
            // Split row cells into contiguous column runs separated by blank columns.
            let mut sorted: Vec<&StreamCell> = cells.iter().collect();
            sorted.sort_by_key(|c| c.col);
            let mut runs: Vec<(u32, u32, Vec<String>)> = Vec::new();
            for c in sorted {
                let txt = c.value.as_display_string().unwrap_or_default().trim().to_string();
                if let Some(last) = runs.last_mut().filter(|(_, max_c, _)| c.col == *max_c + 1) {
                    last.1 = c.col;
                    last.2.push(txt);
                } else { runs.push((c.col, c.col, vec![txt])); }
            }
            let mut next_active = Vec::new();
            for mut b in active.drain(..) {
                if r == b.end_r + 1 {
                    if let Some(pos) = runs.iter().position(|(c1, c2, _)| *c1 <= b.max_c && *c2 >= b.min_c) {
                        let (c1, c2, texts) = runs.remove(pos);
                        b.end_r = r;
                        b.min_c = b.min_c.min(c1);
                        b.max_c = b.max_c.max(c2);
                        let is_rep =
                            !b.headers.is_empty() && texts.len() == b.headers.len() && texts.iter().zip(&b.headers).all(|(a, h)| a.eq_ignore_ascii_case(h));
                        if is_rep { b.repeated.push(r); }
                        else { b.rows += 1; }
                        next_active.push(b);
                        continue;
                    }
                }
                done.push(b);
            }
            for (c1, c2, texts) in runs {
                next_active.push(Block { start_r: r, end_r: r, min_c: c1, max_c: c2, header_r: r, headers: texts, rows: 1, repeated: Vec::new() });
            }
            active = next_active;
        })?;
        done.extend(active);
        done.sort_by_key(|b| (b.start_r, b.min_c));

        Ok(done.into_iter().filter(|b| b.rows >= 2 && b.max_c >= b.min_c).map(|b| DetectedTable {
                ref_a1: format!("{}{}:{}{}", CellRef::col_letters(b.min_c), b.start_r, CellRef::col_letters(b.max_c), b.end_r), header_row: b.header_r,
                headers: b.headers, row_count: b.rows.saturating_sub(1), col_count: (b.max_c - b.min_c + 1) as usize, repeated_header_rows: b.repeated })
            .collect())
    }

    /// Stream a bounded preview slice `(max_rows x max_cols)` without materializing full-sheet ranges.
    pub fn preview_grid(&self, sheet_name: &str, ref_opt: Option<&str>, max_rows: u32, max_cols: u32) -> Result<PreviewGrid> {
        let (raw, sst, styles, d1904) = load_stream_context(self, sheet_name)?;
        let requested = match ref_opt {
            Some(r) => { let s = if r.contains(':') { r.to_string() } else { format!("{r}:{r}") }; Some(RangeRef::parse(&s)?) } None => None
        };
        let (mut min_r, mut max_r, mut min_c, mut max_c) = (u32::MAX, 0u32, u32::MAX, 0u32);
        let mut kept: BTreeMap<u32, HashMap<u32, (CellValue, Option<String>)>> = BTreeMap::new();
        let mut anchor: Option<(u32, u32)> = requested.map(|rg| (rg.start.row, rg.start.col));

        stream_sheet_rows(&raw, &sst, &styles, d1904, |r, cells| {
            if let Some(rg) = requested { if r < rg.start.row || r > rg.end.row { return; } }
            for c in cells {
                if let Some(rg) = requested { if c.col < rg.start.col || c.col > rg.end.col { continue; } }
                min_r = min_r.min(r);
                max_r = max_r.max(r);
                min_c = min_c.min(c.col);
                max_c = max_c.max(c.col);
            }
            if anchor.is_none() && max_r > 0 { anchor = Some((min_r, min_c)); }
            if let Some((sr, sc)) = anchor {
                if r >= sr && r < sr.saturating_add(max_rows) {
                    let entry = kept.entry(r).or_default();
                    for c in cells {
                        if c.col >= sc && c.col < sc.saturating_add(max_cols) && requested.is_none_or(|rg| c.col <= rg.end.col) {
                            entry.insert(c.col, (c.value.clone(), c.formula.clone()));
                        }
                    }
                }
            }
        })?;

        let (sr, er, sc, ec) = match requested {
            Some(rg) => (rg.start.row, rg.end.row, rg.start.col, rg.end.col),
            None if max_r > 0 => (min_r, max_r, min_c, max_c),
            None => {
                return Ok(PreviewGrid { sheet: sheet_name.into(), target_ref: String::new(), total_rows: 0, total_cols: 0, truncated: false, start_row: 0,
                    start_col: 0, rows: Vec::new() });
            }
        };
        let total_rows = er - sr + 1;
        let total_cols = ec - sc + 1;
        let take_r = total_rows.min(max_rows);
        let take_c = total_cols.min(max_cols);
        let mut rows = Vec::with_capacity(take_r as usize);
        for r in sr..sr + take_r {
            let map = kept.get(&r);
            let mut row = Vec::with_capacity(take_c as usize);
            for c in sc..sc + take_c {
                let a1 = CellRef { row: r, col: c }.to_a1();
                let (v, f) = map.and_then(|m| m.get(&c)).cloned().unwrap_or((CellValue::Empty, None));
                row.push((a1, v, f));
            }
            rows.push(row);
        }
        let target_ref = format!("{}{}:{}{}", CellRef::col_letters(sc), sr, CellRef::col_letters(ec), er);
        Ok(PreviewGrid { sheet: sheet_name.into(), target_ref, total_rows, total_cols, truncated: total_rows > max_rows || total_cols > max_cols, start_row: sr,
            start_col: sc, rows })
    }
}

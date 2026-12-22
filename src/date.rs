//! Pure-Rust Excel date/time serial conversions and `styles.xml` number-format detection.
//!
//! Handles both the 1900 date system (including Excel's 1900-02-29 leap-year quirk)
//! and the 1904 date system (`workbookPr/@date1904="1"`), with zero runtime dependencies.

use crate::xml::XmlTree;
use std::collections::HashMap;

/// 1899-12-30 in days since Unix epoch (1970-01-01): accounts for Excel's 1900 leap-year bug
/// for all serials >= 61 (1900-03-01 onwards).
const EPOCH_1900_SHIFTED_DAYS: i64 = -25569;
/// 1904-01-01 in days since Unix epoch (1970-01-01).
const EPOCH_1904_DAYS: i64 = -24107;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DateFormatKind { DateOnly, DateTime }

#[derive(Debug, Clone, Default)]
pub struct StyleDateMap {
    /// For each `cellXfs` index `s`, whether it represents a date or datetime format.
    xf_date_kind: Vec<Option<DateFormatKind>>,
}

impl StyleDateMap {
    /// Parse `xl/styles.xml` and precompute which `cellXfs` style indices are date/time formats.
    pub fn from_styles_xml(tree: &XmlTree) -> Self {
        let mut custom_fmts: HashMap<u32, String> = HashMap::new();
        let Some(root) = tree.root() else { return Self::default(); };

        if let Some(num_fmts) = tree.find_child_local(root, "numFmts") {
            for nf in tree.find_children_local(num_fmts, "numFmt") {
                if let Some(el) = tree.element(nf) {
                    if let (Some(id_s), Some(code)) = (el.attr("numFmtId"), el.attr("formatCode")) {
                        if let Ok(id) = id_s.parse::<u32>() { custom_fmts.insert(id, code.to_string()); }
                    }
                }
            }
        }

        let mut xf_date_kind = Vec::new();
        if let Some(cell_xfs) = tree.find_child_local(root, "cellXfs") {
            for xf in tree.find_children_local(cell_xfs, "xf") {
                let kind = tree.element(xf).and_then(|el| el.attr("numFmtId")).and_then(|s| s.parse::<u32>().ok())
                    .and_then(|id| classify_num_fmt(id, custom_fmts.get(&id).map(String::as_str)));
                xf_date_kind.push(kind);
            }
        }

        Self { xf_date_kind }
    }

    pub fn date_kind(&self, style_index: u32) -> Option<DateFormatKind> { self.xf_date_kind.get(style_index as usize).copied().flatten() }

    /// Find an existing `cellXfs` index with the requested `DateFormatKind`, if any.
    pub fn find_style(&self, kind: DateFormatKind) -> Option<u32> { self.xf_date_kind.iter().position(|k| *k == Some(kind)).map(|i| i as u32) }
}

pub fn classify_num_fmt(num_fmt_id: u32, custom_code: Option<&str>) -> Option<DateFormatKind> {
    // Built-in Excel date/time number format IDs (ECMA-376 §18.8.30).
    match num_fmt_id { 14..=17 => return Some(DateFormatKind::DateOnly), 18..=22 | 45..=47 => return Some(DateFormatKind::DateTime), _ => {} }
    let code = custom_code?;
    classify_format_code(code)
}

/// Inspect a custom Excel number-format string (e.g. `dd.mm.yyyy`, `yyyy-mm-dd hh:mm:ss`)
/// after stripping quoted literals, escaped chars, and `[...]` color/locale directives.
pub fn classify_format_code(code: &str) -> Option<DateFormatKind> {
    // Take only the positive section before `;`.
    let section = code.split(';').next().unwrap_or(code);
    let mut cleaned = String::with_capacity(section.len());
    let mut chars = section.chars().peekable();
    let mut in_quotes = false;
    let mut in_brackets = false;

    while let Some(ch) = chars.next() {
        if in_quotes { if ch == '"' { in_quotes = false; } continue; }
        if in_brackets { if ch == ']' { in_brackets = false; } continue; }
        match ch { '"' => in_quotes = true, '[' => in_brackets = true, '\\' | '_' | '*' => { chars.next(); } _ => cleaned.push(ch.to_ascii_lowercase()) }
    }

    let has_date = cleaned.contains('y') || cleaned.contains('d');
    let has_time = cleaned.contains('h') || cleaned.contains('s');
    if has_date && has_time { Some(DateFormatKind::DateTime) }
    else if has_date { Some(DateFormatKind::DateOnly) }
    else if has_time { Some(DateFormatKind::DateTime) }
    else { None }
}

/// Convert an Excel serial number to `(year, month, day, hour, minute, second)`.
pub fn serial_to_ymdhms(serial: f64, date_1904: bool) -> Option<(i32, u8, u8, u8, u8, u8)> {
    if !serial.is_finite() || serial < 0.0 { return None; }
    let whole_days = serial.floor() as i64;
    let frac = serial - (whole_days as f64);
    let mut total_secs = (frac * 86_400.0).round() as i64;
    let mut day_carry = 0i64;
    if total_secs >= 86_400 {
        total_secs -= 86_400;
        day_carry = 1;
    }

    let unix_days = if date_1904 { EPOCH_1904_DAYS + whole_days + day_carry } else {
        // Serials 1..=59 are 1900-01-01..1900-02-28 (before the fake 1900-02-29 leap day).
        let adj = if whole_days <= 59 { 1 } else { 0 };
        EPOCH_1900_SHIFTED_DAYS + whole_days + adj + day_carry
    };

    let (y, m, d) = civil_from_days(unix_days);
    let hour = (total_secs / 3600) as u8;
    let minute = ((total_secs % 3600) / 60) as u8;
    let second = (total_secs % 60) as u8;
    Some((y, m, d, hour, minute, second))
}

/// Convert `(year, month, day, hour, minute, second)` to an Excel serial number.
pub fn ymdhms_to_serial(year: i32, month: u8, day: u8, hour: u8, minute: u8, second: u8, date_1904: bool) -> f64 {
    let unix_days = days_from_civil(year, month, day);
    let days = if date_1904 { unix_days - EPOCH_1904_DAYS } else {
        let mut s = unix_days - EPOCH_1900_SHIFTED_DAYS;
        if s <= 60 { s -= 1; }
        s
    };
    let frac = (hour as f64 * 3600.0 + minute as f64 * 60.0 + second as f64) / 86_400.0;
    days as f64 + frac
}

/// Howard Hinnant's civil-from-days algorithm (days since 1970-01-01 -> `(Y, M, D)`).
pub(crate) fn civil_from_days(z: i64) -> (i32, u8, u8) {
    let z = z + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = y + if m <= 2 { 1 } else { 0 };
    (year as i32, m as u8, d as u8)
}

/// Howard Hinnant's days-from-civil algorithm (`(Y, M, D)` -> days since 1970-01-01).
pub(crate) fn days_from_civil(y: i32, m: u8, d: u8) -> i64 {
    let y = y as i64 - if m <= 2 { 1 } else { 0 };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = (y - era * 400) as u64;
    let m = m as u64;
    let d = d as u64;
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe as i64 - 719_468
}

pub(crate) fn is_leap_year(y: i32) -> bool { (y % 4 == 0 && y % 100 != 0) || y % 400 == 0 }

pub(crate) fn days_in_month(y: i32, m: u8) -> u8 {
    match m { 1 | 3 | 5 | 7 | 8 | 10 | 12 => 31, 4 | 6 | 9 | 11 => 30, 2 => { if is_leap_year(y) { 29 } else { 28 } } _ => 30 }
}

pub(crate) fn serial_to_unix_days(serial: f64, date_1904: bool) -> Option<i64> {
    if !serial.is_finite() || serial < 0.0 { return None; }
    let whole = serial.floor() as i64;
    Some(if date_1904 { EPOCH_1904_DAYS + whole } else { EPOCH_1900_SHIFTED_DAYS + whole + if whole <= 59 { 1 } else { 0 } })
}

pub(crate) fn unix_days_to_serial(unix_days: i64, date_1904: bool) -> f64 {
    let days = if date_1904 { unix_days - EPOCH_1904_DAYS } else {
        let mut s = unix_days - EPOCH_1900_SHIFTED_DAYS;
        if s <= 60 { s -= 1; }
        s
    };
    days as f64
}

/// Weekday index with Monday=0 .. Friday=4, Saturday=5, Sunday=6.
pub(crate) fn weekday_mon0(unix_days: i64) -> u8 { (unix_days + 3).rem_euclid(7) as u8 }

/// Current UTC `(year, month, day, hour, minute, second)` from `SystemTime::now()`.
pub fn current_utc_ymdhms() -> (i32, u8, u8, u8, u8, u8) {
    let secs = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d| d.as_secs() as i64).unwrap_or(0);
    let days = secs.div_euclid(86_400);
    let rem = secs.rem_euclid(86_400);
    let (y, m, d) = civil_from_days(days);
    ((y), m, d, (rem / 3600) as u8, ((rem % 3600) / 60) as u8, (rem % 60) as u8)
}

/// Convert Unix epoch seconds to Excel serial number.
pub fn unix_secs_to_serial(secs: i64, date_1904: bool) -> f64 {
    let days = secs.div_euclid(86_400);
    let rem = secs.rem_euclid(86_400);
    let (y, m, d) = civil_from_days(days);
    ymdhms_to_serial(y, m, d, (rem / 3600) as u8, ((rem % 3600) / 60) as u8, (rem % 60) as u8, date_1904)
}

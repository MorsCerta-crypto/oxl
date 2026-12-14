//! Built-in Excel function implementations (rounding, dates/workdays, financial,
//! lookup, conditional aggregation, dynamic arrays, text/conversion, and subtotal stats).

use crate::calc::{compare_excel, eval_binary, BinOp, EvalValue};
use crate::date;
use std::collections::HashSet;

// ---------------------------------------------------------------------------
// Precision Rounding & Wildcards
// ---------------------------------------------------------------------------

/// Clean IEEE-754 noise to Excel's 15 significant digits before rounding.
pub(crate) fn clean_sig15(n: f64) -> f64 {
    if !n.is_finite() || n == 0.0 { return 0.0; }
    format!("{n:.14e}").parse::<f64>().unwrap_or(n)
}

/// Excel half-away-from-zero rounding (`ROUND`), `ROUNDUP`, `ROUNDDOWN` / `TRUNC`.
pub(crate) fn excel_round(n: f64, digits: i32, mode: i8) -> f64 {
    if !n.is_finite() || n == 0.0 { return 0.0; }
    let c = clean_sig15(n);
    let sign = if c < 0.0 { -1.0 } else { 1.0 };
    let abs = c.abs();
    let scaled = if digits >= 0 {
        let f = 10f64.powi(digits);
        let p = clean_sig15(abs * f);
        let r = match mode { 0 => (p + 0.5).floor(), 1 => p.ceil(), _ => p.floor() };
        r / f
    } else {
        let f = 10f64.powi(-digits);
        let p = clean_sig15(abs / f);
        let r = match mode { 0 => (p + 0.5).floor(), 1 => p.ceil(), _ => p.floor() };
        r * f
    };
    let out = sign * scaled;
    if out == 0.0 { 0.0 } else { out }
}

/// Case-insensitive Excel wildcard match (`*`, `?`, and `~` escape for `~*`, `~?`, `~~`).
pub(crate) fn matches_wildcard(text: &str, pattern: &str) -> bool {
    enum Pat { Any, One, Lit(char) }
    let mut pat = Vec::new();
    let mut it = pattern.chars();
    while let Some(c) = it.next() {
        match c {
            '~' => pat.push(Pat::Lit(it.next().unwrap_or('~').to_ascii_lowercase())),
            '*' => { if !matches!(pat.last(), Some(Pat::Any)) { pat.push(Pat::Any); } }
            '?' => pat.push(Pat::One),
            ch => pat.push(Pat::Lit(ch.to_ascii_lowercase())),
        }
    }
    let s: Vec<char> = text.chars().map(|c| c.to_ascii_lowercase()).collect();
    let (mut si, mut pi, mut star, mut match_i) = (0usize, 0usize, None, 0usize);
    while si < s.len() {
        if pi < pat.len() {
            match pat[pi] {
                Pat::One => { si += 1; pi += 1; continue; }
                Pat::Lit(c) if c == s[si] => { si += 1; pi += 1; continue; }
                Pat::Any => { star = Some(pi); match_i = si; pi += 1; continue; }
                _ => {}
            }
        }
        if let Some(sp) = star { match_i += 1; si = match_i; pi = sp + 1; } else { return false; }
    }
    while pi < pat.len() && matches!(pat[pi], Pat::Any) { pi += 1; }
    pi == pat.len()
}

pub(crate) fn has_wildcard(s: &str) -> bool { s.contains('*') || s.contains('?') || s.contains('~') }

fn opt_num(args: &[EvalValue], idx: usize, default: f64) -> std::result::Result<f64, EvalValue> {
    match args.get(idx) { None | Some(EvalValue::Omitted) => Ok(default), Some(v) => v.to_number() }
}

fn opt_bool(args: &[EvalValue], idx: usize, default: bool) -> std::result::Result<bool, EvalValue> {
    match args.get(idx) { None | Some(EvalValue::Omitted) => Ok(default), Some(v) => v.to_bool() }
}

fn opt_text(args: &[EvalValue], idx: usize, default: &str) -> std::result::Result<String, EvalValue> {
    match args.get(idx) { None | Some(EvalValue::Omitted) => Ok(default.to_string()), Some(v) => v.to_text() }
}

fn num_or_err(v: f64) -> EvalValue { if v.is_finite() { EvalValue::Number(if v == 0.0 { 0.0 } else { v }) } else { EvalValue::Error("#NUM!".into()) } }

// ---------------------------------------------------------------------------
// Rounding Functions
// ---------------------------------------------------------------------------

pub(crate) fn eval_rounding(name: &str, args: &[EvalValue]) -> EvalValue {
    match name {
        "ROUND" | "ROUNDUP" | "ROUNDDOWN" => {
            if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
            let mode = match name { "ROUND" => 0, "ROUNDUP" => 1, _ => -1 };
            match (args[0].to_number(), args[1].to_number()) {
                (Ok(n), Ok(d)) => num_or_err(excel_round(n, d.trunc() as i32, mode)),
                (Err(e), _) | (_, Err(e)) => e,
            }
        }
        "TRUNC" => {
            if args.is_empty() || args.len() > 2 { return EvalValue::Error("#VALUE!".into()); }
            match (args[0].to_number(), opt_num(args, 1, 0.0)) {
                (Ok(n), Ok(d)) => num_or_err(excel_round(n, d.trunc() as i32, -1)),
                (Err(e), _) | (_, Err(e)) => e,
            }
        }
        "MROUND" => {
            if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
            match (args[0].to_number(), args[1].to_number()) {
                (Ok(n), Ok(m)) => {
                    if m == 0.0 { return EvalValue::Number(0.0); }
                    if (n > 0.0 && m < 0.0) || (n < 0.0 && m > 0.0) { return EvalValue::Error("#NUM!".into()); }
                    let q = clean_sig15(n / m);
                    let r = if q >= 0.0 { (q + 0.5).floor() } else { -((-q) + 0.5).floor() };
                    num_or_err(clean_sig15(r * m))
                }
                (Err(e), _) | (_, Err(e)) => e,
            }
        }
        "CEILING" | "CEILING.MATH" | "FLOOR" | "FLOOR.MATH" => {
            let is_math = name.ends_with(".MATH");
            let is_ceil = name.starts_with("CEILING");
            let max_args = if is_math { 3 } else { 2 };
            let min_args = if is_math { 1 } else { 2 };
            if args.len() < min_args || args.len() > max_args { return EvalValue::Error("#VALUE!".into()); }
            let n = match args[0].to_number() { Ok(v) => v, Err(e) => return e };
            let sig = match opt_num(args, 1, if n < 0.0 && !is_math { -1.0 } else { 1.0 }) { Ok(v) => v, Err(e) => return e };
            let mode = match opt_num(args, 2, 0.0) { Ok(v) => v, Err(e) => return e };
            if n == 0.0 || sig == 0.0 { return EvalValue::Number(0.0); }
            if !is_math && n > 0.0 && sig < 0.0 { return EvalValue::Error("#NUM!".into()); }
            let s = sig.abs();
            let q = clean_sig15(n / s);
            let res = if n < 0.0 && ((is_math && mode != 0.0) || (!is_math && sig < 0.0)) {
                let r = if is_ceil { (-q).ceil() } else { (-q).floor() };
                -r * s
            } else {
                let r = if is_ceil { q.ceil() } else { q.floor() };
                r * s
            };
            num_or_err(clean_sig15(res))
        }
        _ => unreachable!(),
    }
}

// ---------------------------------------------------------------------------
// Date & Workday Functions
// ---------------------------------------------------------------------------

fn parse_date_arg(v: &EvalValue, date_1904: bool) -> std::result::Result<f64, EvalValue> {
    match v.as_scalar() {
        EvalValue::Text(s) => {
            if let Some(serial) = parse_iso_or_de_date(&s, date_1904) { Ok(serial) }
            else { s.trim().parse::<f64>().map_err(|_| EvalValue::Error("#VALUE!".into())) }
        }
        other => other.to_number(),
    }
}

fn parse_iso_or_de_date(s: &str, date_1904: bool) -> Option<f64> {
    let t = s.trim();
    if let Some((y, m, d)) = t.split_once('-').and_then(|(y, r)| r.split_once('-').map(|(m, d)| (y, m, d))) {
        let (y, m, d): (i32, u8, u8) = (y.parse().ok()?, m.parse().ok()?, d.parse().ok()?);
        if (1..=12).contains(&m) && (1..=date::days_in_month(y, m)).contains(&d) {
            return Some(date::ymdhms_to_serial(y, m, d, 0, 0, 0, date_1904));
        }
    }
    if let Some((d, m, y)) = t.split_once('.').and_then(|(d, r)| r.split_once('.').map(|(m, y)| (d, m, y))) {
        let (d, m, y): (u8, u8, i32) = (d.parse().ok()?, m.parse().ok()?, y.parse().ok()?);
        if (1..=12).contains(&m) && (1..=date::days_in_month(y, m)).contains(&d) {
            return Some(date::ymdhms_to_serial(y, m, d, 0, 0, 0, date_1904));
        }
    }
    None
}

fn collect_holidays(arg: Option<&EvalValue>, date_1904: bool) -> std::result::Result<HashSet<i64>, EvalValue> {
    let mut out = HashSet::new();
    let Some(v) = arg else { return Ok(out); };
    if matches!(v, EvalValue::Omitted | EvalValue::Empty) { return Ok(out); }
    let mut flat = Vec::new();
    v.flatten_scalars(&mut flat);
    for item in flat {
        match item {
            EvalValue::Empty => {}
            other => {
                let s = parse_date_arg(&other, date_1904)?;
                let Some(ud) = date::serial_to_unix_days(s, date_1904) else { return Err(EvalValue::Error("#NUM!".into())); };
                out.insert(ud);
            }
        }
    }
    Ok(out)
}

pub(crate) fn eval_date_fn(name: &str, args: &[EvalValue], date_1904: bool) -> EvalValue {
    match name {
        "DATE" => {
            if args.len() != 3 { return EvalValue::Error("#VALUE!".into()); }
            let (Ok(y), Ok(m), Ok(d)) = (args[0].to_number(), args[1].to_number(), args[2].to_number()) else {
                for a in args { if let Err(e) = a.to_number() { return e; } }
                return EvalValue::Error("#VALUE!".into());
            };
            let mut yi = y.trunc() as i32;
            if yi < 0 || yi >= 10000 { return EvalValue::Error("#NUM!".into()); }
            if yi < 1900 { yi += 1900; }
            let total_m = (yi as i64) * 12 + (m.trunc() as i64 - 1);
            let adj_y = total_m.div_euclid(12) as i32;
            let adj_m = (total_m.rem_euclid(12) + 1) as u8;
            let base = date::days_from_civil(adj_y, adj_m, 1) + (d.trunc() as i64 - 1);
            let serial = date::unix_days_to_serial(base, date_1904);
            if serial < 0.0 { EvalValue::Error("#NUM!".into()) } else { EvalValue::Number(serial) }
        }
        "YEAR" | "MONTH" | "DAY" => {
            if args.len() != 1 { return EvalValue::Error("#VALUE!".into()); }
            let s = match parse_date_arg(&args[0], date_1904) { Ok(v) => v, Err(e) => return e };
            let Some((y, m, d, _, _, _)) = date::serial_to_ymdhms(s, date_1904) else { return EvalValue::Error("#NUM!".into()); };
            EvalValue::Number(match name { "YEAR" => y as f64, "MONTH" => m as f64, _ => d as f64 })
        }
        "EDATE" | "EOMONTH" => {
            if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
            let s = match parse_date_arg(&args[0], date_1904) { Ok(v) => v, Err(e) => return e };
            let m_off = match args[1].to_number() { Ok(v) => v.trunc() as i64, Err(e) => return e };
            let Some((y, m, d, _, _, _)) = date::serial_to_ymdhms(s, date_1904) else { return EvalValue::Error("#NUM!".into()); };
            let total_m = (y as i64) * 12 + (m as i64 - 1) + m_off;
            let ny = total_m.div_euclid(12) as i32;
            let nm = (total_m.rem_euclid(12) + 1) as u8;
            let dim = date::days_in_month(ny, nm);
            let nd = if name == "EOMONTH" { dim } else { d.min(dim) };
            let serial = date::ymdhms_to_serial(ny, nm, nd, 0, 0, 0, date_1904);
            if serial < 0.0 { EvalValue::Error("#NUM!".into()) } else { EvalValue::Number(serial) }
        }
        "DAYS" => {
            if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
            let end = match parse_date_arg(&args[0], date_1904) { Ok(v) => v, Err(e) => return e };
            let start = match parse_date_arg(&args[1], date_1904) { Ok(v) => v, Err(e) => return e };
            EvalValue::Number(end.floor() - start.floor())
        }
        "WORKDAY" => {
            if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
            let s = match parse_date_arg(&args[0], date_1904) { Ok(v) => v, Err(e) => return e };
            let delta = match args[1].to_number() { Ok(v) => v.trunc() as i64, Err(e) => return e };
            let holidays = match collect_holidays(args.get(2), date_1904) { Ok(h) => h, Err(e) => return e };
            let Some(mut cur) = date::serial_to_unix_days(s, date_1904) else { return EvalValue::Error("#NUM!".into()); };
            let step = if delta >= 0 { 1 } else { -1 };
            let mut rem = delta.abs();
            while rem > 0 {
                cur += step;
                if date::weekday_mon0(cur) < 5 && !holidays.contains(&cur) { rem -= 1; }
            }
            let serial = date::unix_days_to_serial(cur, date_1904);
            if serial < 0.0 { EvalValue::Error("#NUM!".into()) } else { EvalValue::Number(serial) }
        }
        "NETWORKDAYS" => {
            if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
            let s1 = match parse_date_arg(&args[0], date_1904) { Ok(v) => v, Err(e) => return e };
            let s2 = match parse_date_arg(&args[1], date_1904) { Ok(v) => v, Err(e) => return e };
            let holidays = match collect_holidays(args.get(2), date_1904) { Ok(h) => h, Err(e) => return e };
            let (Some(d1), Some(d2)) = (date::serial_to_unix_days(s1, date_1904), date::serial_to_unix_days(s2, date_1904)) else {
                return EvalValue::Error("#NUM!".into());
            };
            let (lo, hi, sign) = if d1 <= d2 { (d1, d2, 1.0) } else { (d2, d1, -1.0) };
            let mut count = 0i64;
            for day in lo..=hi { if date::weekday_mon0(day) < 5 && !holidays.contains(&day) { count += 1; } }
            EvalValue::Number(sign * count as f64)
        }
        _ => unreachable!(),
    }
}

// ---------------------------------------------------------------------------
// Financial Functions (PMT, PV, FV, NPV, IRR, XNPV, XIRR)
// ---------------------------------------------------------------------------

fn collect_numeric_series(args: &[EvalValue]) -> std::result::Result<Vec<f64>, EvalValue> {
    let mut vals = Vec::new();
    for a in args {
        match a {
            EvalValue::Range(rows) => {
                for r in rows {
                    for c in r {
                        match c {
                            EvalValue::Number(n) => vals.push(*n),
                            EvalValue::Error(_) => return Err(c.clone()),
                            _ => {}
                        }
                    }
                }
            }
            EvalValue::Omitted => {}
            other => vals.push(other.to_number()?),
        }
    }
    Ok(vals)
}

fn solve_rate<F, D>(f: F, df: D, guess: f64) -> Option<f64>
where F: Fn(f64) -> f64, D: Fn(f64) -> f64 {
    let mut r = if guess > -0.999999 { guess } else { 0.1 };
    for _ in 0..100 {
        let y = f(r);
        if y.is_finite() && y.abs() < 1e-10 { return Some(r); }
        let dy = df(r);
        if !dy.is_finite() || dy.abs() < 1e-14 { break; }
        let next = r - y / dy;
        if !next.is_finite() || next <= -0.99999999 { break; }
        if (next - r).abs() < 1e-11 && f(next).abs() < 1e-8 { return Some(next); }
        r = next;
    }
    // Bracketed bisection fallback over [-0.9999, 100.0]
    let grid = [-0.9999, -0.99, -0.9, -0.5, -0.2, -0.05, 0.0, 0.05, 0.1, 0.25, 0.5, 1.0, 2.0, 5.0, 15.0, 50.0, 100.0];
    for w in grid.windows(2) {
        let (mut a, mut b) = (w[0], w[1]);
        let (mut fa, fb) = (f(a), f(b));
        if !fa.is_finite() || !fb.is_finite() { continue; }
        if fa.abs() < 1e-10 { return Some(a); }
        if fb.abs() < 1e-10 { return Some(b); }
        if fa * fb < 0.0 {
            for _ in 0..120 {
                let mid = 0.5 * (a + b);
                let fm = f(mid);
                if fm.abs() < 1e-11 || (b - a).abs() < 1e-12 { return Some(mid); }
                if fa * fm < 0.0 { b = mid; } else { a = mid; fa = fm; }
            }
            return Some(0.5 * (a + b));
        }
    }
    None
}

pub(crate) fn eval_financial(name: &str, args: &[EvalValue], date_1904: bool) -> EvalValue {
    match name {
        "PMT" | "PV" | "FV" => {
            if args.len() < 3 || args.len() > 5 { return EvalValue::Error("#VALUE!".into()); }
            let rate = match args[0].to_number() { Ok(v) => v, Err(e) => return e };
            let nper = match args[1].to_number() { Ok(v) => v, Err(e) => return e };
            let third = match opt_num(args, 2, 0.0) { Ok(v) => v, Err(e) => return e };
            let fourth = match opt_num(args, 3, 0.0) { Ok(v) => v, Err(e) => return e };
            let pay_type = match opt_num(args, 4, 0.0) { Ok(v) => if v != 0.0 { 1.0 } else { 0.0 }, Err(e) => return e };
            let res = match name {
                "PMT" => {
                    let (pv, fv) = (third, fourth);
                    if rate == 0.0 {
                        if nper == 0.0 { return EvalValue::Error("#DIV/0!".into()); }
                        -(pv + fv) / nper
                    } else {
                        let factor = (1.0 + rate).powf(nper);
                        -(pv * factor + fv) * rate / ((1.0 + rate * pay_type) * (factor - 1.0))
                    }
                }
                "PV" => {
                    let (pmt, fv) = (third, fourth);
                    if rate == 0.0 { -(fv + pmt * nper) } else {
                        let factor = (1.0 + rate).powf(nper);
                        -(fv + pmt * (1.0 + rate * pay_type) * (factor - 1.0) / rate) / factor
                    }
                }
                _ => {
                    let (pmt, pv) = (third, fourth);
                    if rate == 0.0 { -(pv + pmt * nper) } else {
                        let factor = (1.0 + rate).powf(nper);
                        -(pv * factor + pmt * (1.0 + rate * pay_type) * (factor - 1.0) / rate)
                    }
                }
            };
            num_or_err(res)
        }
        "NPV" => {
            if args.len() < 2 { return EvalValue::Error("#VALUE!".into()); }
            let rate = match args[0].to_number() { Ok(v) => v, Err(e) => return e };
            if rate == -1.0 { return EvalValue::Error("#DIV/0!".into()); }
            let cfs = match collect_numeric_series(&args[1..]) { Ok(v) => v, Err(e) => return e };
            let sum: f64 = cfs.iter().enumerate().map(|(i, cf)| cf / (1.0 + rate).powi((i + 1) as i32)).sum();
            num_or_err(sum)
        }
        "IRR" => {
            if args.is_empty() || args.len() > 2 { return EvalValue::Error("#VALUE!".into()); }
            let cfs = match collect_numeric_series(&args[0..1]) { Ok(v) => v, Err(e) => return e };
            let guess = match opt_num(args, 1, 0.1) { Ok(v) => v, Err(e) => return e };
            let has_pos = cfs.iter().any(|&v| v > 0.0);
            let has_neg = cfs.iter().any(|&v| v < 0.0);
            if !has_pos || !has_neg { return EvalValue::Error("#NUM!".into()); }
            let f = |r: f64| cfs.iter().enumerate().map(|(i, cf)| cf / (1.0 + r).powi(i as i32)).sum::<f64>();
            let df = |r: f64| cfs.iter().enumerate().skip(1).map(|(i, cf)| -(i as f64) * cf / (1.0 + r).powi((i + 1) as i32)).sum::<f64>();
            match solve_rate(f, df, guess) { Some(r) => num_or_err(r), None => EvalValue::Error("#NUM!".into()) }
        }
        "XNPV" | "XIRR" => {
            let is_xnpv = name == "XNPV";
            if (is_xnpv && args.len() != 3) || (!is_xnpv && (args.len() < 2 || args.len() > 3)) {
                return EvalValue::Error("#VALUE!".into());
            }
            let (v_idx, d_idx) = if is_xnpv { (1, 2) } else { (0, 1) };
            let mut v_flat = Vec::new();
            let mut d_flat = Vec::new();
            args[v_idx].flatten_scalars(&mut v_flat);
            args[d_idx].flatten_scalars(&mut d_flat);
            if v_flat.len() != d_flat.len() || v_flat.is_empty() { return EvalValue::Error("#NUM!".into()); }
            let mut cfs = Vec::with_capacity(v_flat.len());
            let mut days = Vec::with_capacity(d_flat.len());
            for (v, d) in v_flat.iter().zip(d_flat.iter()) {
                cfs.push(match v.to_number() { Ok(n) => n, Err(e) => return e });
                days.push(match parse_date_arg(d, date_1904) { Ok(n) => n.floor(), Err(e) => return e });
            }
            let d0 = days[0];
            if days.iter().any(|&d| d < d0) { return EvalValue::Error("#NUM!".into()); }
            let exps: Vec<f64> = days.iter().map(|&d| (d - d0) / 365.0).collect();
            if is_xnpv {
                let rate = match args[0].to_number() { Ok(v) => v, Err(e) => return e };
                if rate <= -1.0 { return EvalValue::Error("#NUM!".into()); }
                let sum: f64 = cfs.iter().zip(&exps).map(|(cf, &e)| cf / (1.0 + rate).powf(e)).sum();
                num_or_err(sum)
            } else {
                let guess = match opt_num(args, 2, 0.1) { Ok(v) => v, Err(e) => return e };
                if !cfs.iter().any(|&v| v > 0.0) || !cfs.iter().any(|&v| v < 0.0) { return EvalValue::Error("#NUM!".into()); }
                let f = |r: f64| cfs.iter().zip(&exps).map(|(cf, &e)| cf / (1.0 + r).powf(e)).sum::<f64>();
                let df = |r: f64| cfs.iter().zip(&exps).map(|(cf, &e)| if e == 0.0 { 0.0 } else { -e * cf / (1.0 + r).powf(e + 1.0) }).sum::<f64>();
                match solve_rate(f, df, guess) { Some(r) => num_or_err(r), None => EvalValue::Error("#NUM!".into()) }
            }
        }
        _ => unreachable!(),
    }
}

// ---------------------------------------------------------------------------
// Unified Conditional Aggregation (*IF / *IFS)
// ---------------------------------------------------------------------------

pub(crate) fn matches_criteria(val: &EvalValue, criteria: &EvalValue) -> bool {
    if let EvalValue::Text(s) = criteria {
        let trimmed = s.trim();
        for (prefix, op) in [(">=", BinOp::Ge), ("<=", BinOp::Le), ("<>", BinOp::Ne), (">", BinOp::Gt), ("<", BinOp::Lt), ("=", BinOp::Eq)] {
            if let Some(rest) = trimmed.strip_prefix(prefix) {
                if matches!(op, BinOp::Eq | BinOp::Ne) && has_wildcard(rest) {
                    let matched = matches!(val, EvalValue::Text(t) if matches_wildcard(t, rest));
                    return if matches!(op, BinOp::Eq) { matched } else { !matched };
                }
                let rhs = if rest.is_empty() { EvalValue::Empty }
                else if let Ok(n) = rest.trim().parse::<f64>() { EvalValue::Number(n) }
                else if rest.eq_ignore_ascii_case("TRUE") { EvalValue::Bool(true) }
                else if rest.eq_ignore_ascii_case("FALSE") { EvalValue::Bool(false) }
                else { EvalValue::Text(rest.to_string()) };
                return matches!(eval_binary(op, val.clone(), rhs), EvalValue::Bool(true));
            }
        }
        if has_wildcard(trimmed) {
            return matches!(val, EvalValue::Text(t) if matches_wildcard(t, trimmed));
        }
    }
    compare_excel(val, criteria) == 0
}

#[derive(Clone, Copy)]
enum CondAgg { Sum, Count, Average, Min, Max }

pub(crate) fn eval_conditional_agg(name: &str, args: &[EvalValue]) -> EvalValue {
    let (agg, target_arg, pair_args) = match name {
        "SUMIF" | "AVERAGEIF" => {
            if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
            let tgt = match args.get(2) { None | Some(EvalValue::Omitted) => &args[0], Some(v) => v };
            (if name == "SUMIF" { CondAgg::Sum } else { CondAgg::Average }, Some(tgt), &args[0..2])
        }
        "COUNTIF" => {
            if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
            (CondAgg::Count, None, &args[0..2])
        }
        "COUNTIFS" => {
            if args.len() < 2 || args.len() % 2 != 0 { return EvalValue::Error("#VALUE!".into()); }
            (CondAgg::Count, None, args)
        }
        "SUMIFS" | "AVERAGEIFS" | "MINIFS" | "MAXIFS" => {
            if args.len() < 3 || args.len() % 2 == 0 { return EvalValue::Error("#VALUE!".into()); }
            let kind = match name { "SUMIFS" => CondAgg::Sum, "AVERAGEIFS" => CondAgg::Average, "MINIFS" => CondAgg::Min, _ => CondAgg::Max };
            (kind, Some(&args[0]), &args[1..])
        }
        _ => unreachable!(),
    };

    let target_vals = target_arg.map(|t| { let mut v = Vec::new(); t.flatten_scalars(&mut v); v });
    let mut expected_len = target_vals.as_ref().map(Vec::len);
    let mut pairs = Vec::with_capacity(pair_args.len() / 2);
    for chunk in pair_args.chunks(2) {
        let mut rv = Vec::new();
        chunk[0].flatten_scalars(&mut rv);
        if let Some(len) = expected_len { if rv.len() != len { return EvalValue::Error("#VALUE!".into()); } }
        else { expected_len = Some(rv.len()); }
        pairs.push((rv, chunk[1].as_scalar()));
    }
    let len = expected_len.unwrap_or(0);
    let (mut sum, mut count, mut ext) = (0.0f64, 0usize, None::<f64>);
    for i in 0..len {
        if !pairs.iter().all(|(rv, crit)| matches_criteria(&rv[i], crit)) { continue; }
        match agg {
            CondAgg::Count => count += 1,
            _ => match &target_vals.as_ref().unwrap()[i] {
                EvalValue::Number(n) => {
                    sum += *n;
                    count += 1;
                    ext = Some(match (ext, agg) { (None, _) => *n, (Some(c), CondAgg::Min) => c.min(*n), (Some(c), _) => c.max(*n) });
                }
                EvalValue::Error(_) => return target_vals.as_ref().unwrap()[i].clone(),
                _ => {}
            },
        }
    }
    match agg {
        CondAgg::Sum => EvalValue::Number(sum),
        CondAgg::Count => EvalValue::Number(count as f64),
        CondAgg::Average => if count == 0 { EvalValue::Error("#DIV/0!".into()) } else { EvalValue::Number(sum / count as f64) },
        CondAgg::Min | CondAgg::Max => EvalValue::Number(ext.unwrap_or(0.0)),
    }
}

// ---------------------------------------------------------------------------
// Unified Lookup Core (XMATCH, XLOOKUP, MATCH, VLOOKUP, INDEX)
// ---------------------------------------------------------------------------

fn find_match(vals: &[EvalValue], needle: &EvalValue, match_mode: i32, search_mode: i32) -> std::result::Result<Option<usize>, EvalValue> {
    let eq = |v: &EvalValue| -> bool {
        if match_mode == 2 {
            if let (EvalValue::Text(t), EvalValue::Text(p)) = (v, needle) { return matches_wildcard(t, p); }
        }
        compare_excel(v, needle) == 0
    };
    if matches!(search_mode, 2 | -2) {
        let asc = search_mode == 2;
        let (mut lo, mut hi) = (0usize, vals.len());
        while lo < hi {
            let mid = (lo + hi) / 2;
            let c = compare_excel(&vals[mid], needle);
            if c == 0 { return Ok(Some(mid)); }
            if (asc && c < 0) || (!asc && c > 0) { lo = mid + 1; } else { hi = mid; }
        }
        return Ok(match (match_mode, asc) {
            (0, _) => None,
            (-1, true) => lo.checked_sub(1),
            (1, true) => if lo < vals.len() { Some(lo) } else { None },
            (-1, false) => if lo < vals.len() { Some(lo) } else { None },
            (1, false) => lo.checked_sub(1),
            _ => return Err(EvalValue::Error("#VALUE!".into())),
        });
    }
    let indices: Vec<usize> = match search_mode {
        1 => (0..vals.len()).collect(),
        -1 => (0..vals.len()).rev().collect(),
        _ => return Err(EvalValue::Error("#VALUE!".into())),
    };
    match match_mode {
        0 | 2 => Ok(indices.into_iter().find(|&i| eq(&vals[i]))),
        -1 | 1 => {
            if let Some(exact) = indices.iter().copied().find(|&i| compare_excel(&vals[i], needle) == 0) { return Ok(Some(exact)); }
            let mut best: Option<usize> = None;
            for i in indices {
                let c = compare_excel(&vals[i], needle);
                let ok = if match_mode == -1 { c < 0 } else { c > 0 };
                if !ok { continue; }
                let better = match best {
                    None => true,
                    Some(b) => { let cb = compare_excel(&vals[i], &vals[b]); if match_mode == -1 { cb > 0 } else { cb < 0 } }
                };
                if better { best = Some(i); }
            }
            Ok(best)
        }
        _ => Err(EvalValue::Error("#VALUE!".into())),
    }
}

pub(crate) fn eval_lookup(name: &str, args: &[EvalValue]) -> EvalValue {
    match name {
        "XMATCH" => {
            if args.len() < 2 || args.len() > 4 { return EvalValue::Error("#VALUE!".into()); }
            let needle = args[0].as_scalar();
            let mut vals = Vec::new();
            args[1].flatten_scalars(&mut vals);
            let mm = match opt_num(args, 2, 0.0) { Ok(v) => v.trunc() as i32, Err(e) => return e };
            let sm = match opt_num(args, 3, 1.0) { Ok(v) => v.trunc() as i32, Err(e) => return e };
            match find_match(&vals, &needle, mm, sm) {
                Ok(Some(i)) => EvalValue::Number((i + 1) as f64),
                Ok(None) => EvalValue::Error("#N/A".into()),
                Err(e) => e,
            }
        }
        "MATCH" => {
            if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
            let needle = args[0].as_scalar();
            let mut vals = Vec::new();
            args[1].flatten_scalars(&mut vals);
            let mt = match opt_num(args, 2, 1.0) { Ok(v) => v.trunc() as i32, Err(e) => return e };
            let (mm, sm) = match mt { 0 => (2, 1), 1 => (-1, 2), -1 => (1, -2), _ => return EvalValue::Error("#VALUE!".into()) };
            match find_match(&vals, &needle, mm, sm) {
                Ok(Some(i)) => EvalValue::Number((i + 1) as f64),
                Ok(None) => EvalValue::Error("#N/A".into()),
                Err(e) => e,
            }
        }
        "VLOOKUP" => {
            if args.len() < 3 || args.len() > 4 { return EvalValue::Error("#VALUE!".into()); }
            let needle = args[0].as_scalar();
            let EvalValue::Range(ref rows) = args[1] else { return EvalValue::Error("#VALUE!".into()); };
            let col_idx = match args[2].to_number() { Ok(v) if v >= 1.0 => v.trunc() as usize, Ok(_) => return EvalValue::Error("#VALUE!".into()), Err(e) => return e };
            let approx = match opt_bool(args, 3, true) { Ok(b) => b, Err(e) => return e };
            let first_col: Vec<EvalValue> = rows.iter().map(|r| r.first().cloned().unwrap_or(EvalValue::Empty)).collect();
            let (mm, sm) = if approx { (-1, 2) } else { (2, 1) };
            match find_match(&first_col, &needle, mm, sm) {
                Ok(Some(i)) => rows[i].get(col_idx - 1).cloned().unwrap_or_else(|| EvalValue::Error("#REF!".into())),
                Ok(None) => EvalValue::Error("#N/A".into()),
                Err(e) => e,
            }
        }
        "XLOOKUP" => {
            if args.len() < 3 || args.len() > 6 { return EvalValue::Error("#VALUE!".into()); }
            let needle = args[0].as_scalar();
            let (lookup_rows, lookup_cols) = match &args[1] {
                EvalValue::Range(g) => (g.len(), g.first().map_or(0, Vec::len)),
                _ => (1, 1),
            };
            let is_horizontal = lookup_rows == 1 && lookup_cols > 1;
            let mut lvals = Vec::new();
            args[1].flatten_scalars(&mut lvals);
            let if_not_found = match args.get(3) { None | Some(EvalValue::Omitted) => EvalValue::Error("#N/A".into()), Some(v) => v.clone() };
            let mm = match opt_num(args, 4, 0.0) { Ok(v) => v.trunc() as i32, Err(e) => return e };
            let sm = match opt_num(args, 5, 1.0) { Ok(v) => v.trunc() as i32, Err(e) => return e };
            let idx = match find_match(&lvals, &needle, mm, sm) {
                Ok(Some(i)) => i,
                Ok(None) => return if_not_found,
                Err(e) => return e,
            };
            match &args[2] {
                EvalValue::Range(ret) => {
                    if is_horizontal {
                        let rcols = ret.first().map_or(0, Vec::len);
                        if rcols != lvals.len() { return EvalValue::Error("#VALUE!".into()); }
                        if ret.len() == 1 { ret[0][idx].clone() } else { EvalValue::Range(ret.iter().map(|r| vec![r[idx].clone()]).collect()) }
                    } else {
                        if ret.len() != lvals.len() { return EvalValue::Error("#VALUE!".into()); }
                        if ret[idx].len() == 1 { ret[idx][0].clone() } else { EvalValue::Range(vec![ret[idx].clone()]) }
                    }
                }
                other => if lvals.len() == 1 { other.clone() } else { EvalValue::Error("#VALUE!".into()) },
            }
        }
        "INDEX" => {
            if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
            let EvalValue::Range(ref grid) = args[0] else { return EvalValue::Error("#VALUE!".into()); };
            let r = match opt_num(args, 1, 0.0) { Ok(v) if v >= 0.0 => v.trunc() as usize, Ok(_) => return EvalValue::Error("#VALUE!".into()), Err(e) => return e };
            let c = match opt_num(args, 2, 0.0) { Ok(v) if v >= 0.0 => v.trunc() as usize, Ok(_) => return EvalValue::Error("#VALUE!".into()), Err(e) => return e };
            let (nr, nc) = (grid.len(), grid.first().map_or(0, Vec::len));
            if args.len() == 2 && nr == 1 && r > 0 {
                return grid[0].get(r - 1).cloned().unwrap_or_else(|| EvalValue::Error("#REF!".into()));
            }
            if r == 0 && c == 0 { return EvalValue::Range(grid.clone()); }
            if r == 0 {
                if c > nc { return EvalValue::Error("#REF!".into()); }
                return EvalValue::Range(grid.iter().map(|row| vec![row.get(c - 1).cloned().unwrap_or(EvalValue::Empty)]).collect());
            }
            if c == 0 {
                if r > nr { return EvalValue::Error("#REF!".into()); }
                if nc == 1 { return grid[r - 1][0].clone(); }
                return EvalValue::Range(vec![grid[r - 1].clone()]);
            }
            grid.get(r - 1).and_then(|row| row.get(c - 1)).cloned().unwrap_or_else(|| EvalValue::Error("#REF!".into()))
        }
        _ => unreachable!(),
    }
}

// ---------------------------------------------------------------------------
// Dynamic Array Functions (FILTER, SORT, UNIQUE)
// ---------------------------------------------------------------------------

fn to_grid(v: &EvalValue) -> Vec<Vec<EvalValue>> {
    match v { EvalValue::Range(g) => g.clone(), other => vec![vec![other.clone()]] }
}

fn transpose(g: &[Vec<EvalValue>]) -> Vec<Vec<EvalValue>> {
    let nc = g.first().map_or(0, Vec::len);
    (0..nc).map(|c| g.iter().map(|r| r.get(c).cloned().unwrap_or(EvalValue::Empty)).collect()).collect()
}

pub(crate) fn eval_dynamic_array(name: &str, args: &[EvalValue]) -> EvalValue {
    match name {
        "FILTER" => {
            if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
            let grid = to_grid(&args[0]);
            let inc = to_grid(&args[1]);
            let (nr, nc) = (grid.len(), grid.first().map_or(0, Vec::len));
            let (ir, ic) = (inc.len(), inc.first().map_or(0, Vec::len));
            let out = if ir == nr && ic == 1 {
                let mut rows = Vec::new();
                for (r, flag) in grid.iter().zip(inc.iter()) {
                    match flag[0].to_bool() { Ok(true) => rows.push(r.clone()), Ok(false) => {} Err(e) => return e }
                }
                rows
            } else if ir == 1 && ic == nc {
                let mut keep = Vec::new();
                for (c, flag) in inc[0].iter().enumerate() {
                    match flag.to_bool() { Ok(true) => keep.push(c), Ok(false) => {} Err(e) => return e }
                }
                if keep.is_empty() { Vec::new() } else { grid.iter().map(|r| keep.iter().map(|&c| r[c].clone()).collect()).collect() }
            } else { return EvalValue::Error("#VALUE!".into()); };
            if out.is_empty() {
                match args.get(2) { None | Some(EvalValue::Omitted) => EvalValue::Error("#CALC!".into()), Some(v) => v.clone() }
            } else { EvalValue::Range(out) }
        }
        "SORT" => {
            if args.is_empty() || args.len() > 4 { return EvalValue::Error("#VALUE!".into()); }
            let grid = to_grid(&args[0]);
            let idx = match opt_num(args, 1, 1.0) { Ok(v) if v >= 1.0 => v.trunc() as usize, _ => return EvalValue::Error("#VALUE!".into()) };
            let order = match opt_num(args, 2, 1.0) { Ok(v) if v == 1.0 || v == -1.0 => v as i8, _ => return EvalValue::Error("#VALUE!".into()) };
            let by_col = match opt_bool(args, 3, false) { Ok(b) => b, Err(e) => return e };
            let mut work = if by_col { transpose(&grid) } else { grid };
            let key_len = work.first().map_or(0, Vec::len);
            if idx > key_len { return EvalValue::Error("#VALUE!".into()); }
            work.sort_by(|a, b| {
                let c = compare_excel(&a[idx - 1], &b[idx - 1]);
                (c * order).cmp(&0)
            });
            EvalValue::Range(if by_col { transpose(&work) } else { work })
        }
        "UNIQUE" => {
            if args.is_empty() || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
            let grid = to_grid(&args[0]);
            let by_col = match opt_bool(args, 1, false) { Ok(b) => b, Err(e) => return e };
            let exactly_once = match opt_bool(args, 2, false) { Ok(b) => b, Err(e) => return e };
            let work = if by_col { transpose(&grid) } else { grid };
            let rows_eq = |a: &[EvalValue], b: &[EvalValue]| a.len() == b.len() && a.iter().zip(b).all(|(x, y)| compare_excel(x, y) == 0);
            let mut out = Vec::new();
            for (i, row) in work.iter().enumerate() {
                if exactly_once {
                    if work.iter().filter(|other| rows_eq(row, other)).count() == 1 { out.push(row.clone()); }
                } else if !work[..i].iter().any(|prev| rows_eq(row, prev)) {
                    out.push(row.clone());
                }
            }
            if out.is_empty() { return EvalValue::Error("#CALC!".into()); }
            EvalValue::Range(if by_col { transpose(&out) } else { out })
        }
        _ => unreachable!(),
    }
}

// ---------------------------------------------------------------------------
// Text & Conversion Functions (MID, SUBSTITUTE, TEXTJOIN, VALUE, NUMBERVALUE, TEXT)
// ---------------------------------------------------------------------------

fn format_number_text(n: f64, fmt: &str) -> String {
    let parts: Vec<&str> = fmt.split(';').collect();
    let (sec, val) = if n < 0.0 && parts.len() >= 2 { (parts[1], n.abs()) } else if n == 0.0 && parts.len() >= 3 { (parts[2], 0.0) } else { (parts[0], n) };
    let is_pct = sec.contains('%');
    let v = if is_pct { val * 100.0 } else { val };
    let clean: String = sec.chars().filter(|c| !matches!(c, '"' | '\\')).collect();
    let dec = clean.split('.').nth(1).map(|f| f.chars().filter(|c| matches!(c, '0' | '#')).count()).unwrap_or(0);
    let use_sep = clean.split('.').next().unwrap_or("").contains(',');
    let rounded = excel_round(v, dec as i32, 0);
    let raw = format!("{:.*}", dec, rounded.abs());
    let (int_p, frac_p) = raw.split_once('.').map_or((raw.as_str(), ""), |(a, b)| (a, b));
    let min_int = clean.split('.').next().unwrap_or("").chars().filter(|&c| c == '0').count().max(1);
    let padded = if int_p.len() < min_int { format!("{}{int_p}", "0".repeat(min_int - int_p.len())) } else { int_p.to_string() };
    let grouped = if use_sep {
        let chars: Vec<char> = padded.chars().collect();
        let mut s = String::new();
        for (i, ch) in chars.iter().enumerate() {
            if i > 0 && (chars.len() - i) % 3 == 0 { s.push(','); }
            s.push(*ch);
        }
        s
    } else { padded };
    let sign = if rounded < 0.0 && !(n < 0.0 && parts.len() >= 2) { "-" } else { "" };
    let num_str = if dec > 0 { format!("{sign}{grouped}.{frac_p}") } else { format!("{sign}{grouped}") };
    let prefix: String = clean.chars().take_while(|c| !matches!(c, '0' | '#' | '.')).collect();
    let suffix: String = clean.chars().rev().take_while(|c| !matches!(c, '0' | '#' | '.')).collect::<String>().chars().rev().collect();
    format!("{prefix}{num_str}{suffix}")
}

fn format_date_text(serial: f64, fmt: &str, date_1904: bool) -> Option<String> {
    let (y, m, d, hh, mm, ss) = date::serial_to_ymdhms(serial, date_1904)?;
    let months = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    let days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];
    let wd = date::serial_to_unix_days(serial, date_1904).map(date::weekday_mon0).unwrap_or(0) as usize;
    let mut out = String::new();
    let chars: Vec<char> = fmt.chars().collect();
    let (mut i, mut seen_h) = (0usize, false);
    while i < chars.len() {
        let ch = chars[i];
        if ch == '"' { i += 1; while i < chars.len() && chars[i] != '"' { out.push(chars[i]); i += 1; } i += 1; continue; }
        let lo = ch.to_ascii_lowercase();
        if matches!(lo, 'y' | 'm' | 'd' | 'h' | 's') {
            let start = i;
            while i < chars.len() && chars[i].to_ascii_lowercase() == lo { i += 1; }
            let n = i - start;
            match lo {
                'y' => out.push_str(&if n <= 2 { format!("{:02}", y % 100) } else { format!("{y:04}") }),
                'd' => out.push_str(&match n { 1 => format!("{d}"), 2 => format!("{d:02}"), 3 => days[wd][..3].into(), _ => days[wd].into() }),
                'h' => { seen_h = true; out.push_str(&if n >= 2 { format!("{hh:02}") } else { format!("{hh}") }); }
                's' => out.push_str(&if n >= 2 { format!("{ss:02}") } else { format!("{ss}") }),
                'm' => {
                    let is_min = seen_h || chars[i..].iter().take_while(|c| !c.is_alphabetic()).count() < chars[i..].len()
                        && chars[i..].iter().find(|c| c.is_alphabetic()).is_some_and(|c| c.eq_ignore_ascii_case(&'s'));
                    if is_min { out.push_str(&if n >= 2 { format!("{mm:02}") } else { format!("{mm}") }); }
                    else { out.push_str(&match n { 1 => format!("{m}"), 2 => format!("{m:02}"), 3 => months[(m - 1) as usize][..3].into(), _ => months[(m - 1) as usize].into() }); }
                }
                _ => {}
            }
        } else { out.push(ch); i += 1; }
    }
    Some(out)
}

pub(crate) fn eval_text_fn(name: &str, args: &[EvalValue], date_1904: bool) -> EvalValue {
    match name {
        "MID" => {
            if args.len() != 3 { return EvalValue::Error("#VALUE!".into()); }
            let s = match args[0].to_text() { Ok(v) => v, Err(e) => return e };
            let start = match args[1].to_number() { Ok(v) if v >= 1.0 => (v.trunc() as usize) - 1, _ => return EvalValue::Error("#VALUE!".into()) };
            let count = match args[2].to_number() { Ok(v) if v >= 0.0 => v.trunc() as usize, _ => return EvalValue::Error("#VALUE!".into()) };
            EvalValue::Text(s.chars().skip(start).take(count).collect())
        }
        "SUBSTITUTE" => {
            if args.len() < 3 || args.len() > 4 { return EvalValue::Error("#VALUE!".into()); }
            let text = match args[0].to_text() { Ok(v) => v, Err(e) => return e };
            let old = match args[1].to_text() { Ok(v) => v, Err(e) => return e };
            let new = match args[2].to_text() { Ok(v) => v, Err(e) => return e };
            if old.is_empty() { return EvalValue::Text(text); }
            match args.get(3) {
                None | Some(EvalValue::Omitted) => EvalValue::Text(text.replace(&old, &new)),
                Some(v) => {
                    let inst = match v.to_number() { Ok(n) if n >= 1.0 => n.trunc() as usize, _ => return EvalValue::Error("#VALUE!".into()) };
                    let mut out = String::new();
                    let (mut rest, mut seen) = (text.as_str(), 0usize);
                    while let Some(pos) = rest.find(&old) {
                        seen += 1;
                        out.push_str(&rest[..pos]);
                        if seen == inst { out.push_str(&new); out.push_str(&rest[pos + old.len()..]); return EvalValue::Text(out); }
                        out.push_str(&old);
                        rest = &rest[pos + old.len()..];
                    }
                    out.push_str(rest);
                    EvalValue::Text(out)
                }
            }
        }
        "TEXTJOIN" => {
            if args.len() < 3 { return EvalValue::Error("#VALUE!".into()); }
            let delim = match args[0].to_text() { Ok(v) => v, Err(e) => return e };
            let ignore_empty = match args[1].to_bool() { Ok(b) => b, Err(e) => return e };
            let mut parts = Vec::new();
            for a in &args[2..] {
                let mut flat = Vec::new();
                a.flatten_scalars(&mut flat);
                for v in flat {
                    let t = match v.to_text() { Ok(s) => s, Err(e) => return e };
                    if !ignore_empty || !t.is_empty() { parts.push(t); }
                }
            }
            EvalValue::Text(parts.join(&delim))
        }
        "VALUE" => {
            if args.len() != 1 { return EvalValue::Error("#VALUE!".into()); }
            match args[0].as_scalar() {
                EvalValue::Number(n) => EvalValue::Number(n),
                EvalValue::Empty => EvalValue::Number(0.0),
                EvalValue::Text(s) => {
                    if let Some(serial) = parse_iso_or_de_date(&s, date_1904) { return EvalValue::Number(serial); }
                    let mut t = s.trim().replace(['$', '€', '£', ' '], "");
                    let is_pct = t.ends_with('%');
                    if is_pct { t.pop(); }
                    t = t.replace(',', "");
                    match t.parse::<f64>() { Ok(n) => EvalValue::Number(if is_pct { n / 100.0 } else { n }), Err(_) => EvalValue::Error("#VALUE!".into()) }
                }
                err @ (EvalValue::Error(_) | EvalValue::Unsupported(_) | EvalValue::Cycle) => err,
                _ => EvalValue::Error("#VALUE!".into()),
            }
        }
        "NUMBERVALUE" => {
            if args.is_empty() || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
            let raw = match args[0].to_text() { Ok(v) => v, Err(e) => return e };
            let dec_sep = match opt_text(args, 1, ".") { Ok(s) if !s.is_empty() => s.chars().next().unwrap(), Ok(_) => return EvalValue::Error("#VALUE!".into()), Err(e) => return e };
            let grp_sep = match opt_text(args, 2, if dec_sep == ',' { "." } else { "," }) {
                Ok(s) if !s.is_empty() => s.chars().next().unwrap(), Ok(_) => return EvalValue::Error("#VALUE!".into()), Err(e) => return e
            };
            if dec_sep == grp_sep { return EvalValue::Error("#VALUE!".into()); }
            let mut s: String = raw.chars().filter(|c| !c.is_whitespace()).collect();
            if s.is_empty() { return EvalValue::Number(0.0); }
            let mut pcts = 0u32;
            while s.ends_with('%') { s.pop(); pcts += 1; }
            if s.matches(dec_sep).count() > 1 { return EvalValue::Error("#VALUE!".into()); }
            if let Some(di) = s.find(dec_sep) {
                if s[di + dec_sep.len_utf8()..].contains(grp_sep) { return EvalValue::Error("#VALUE!".into()); }
            }
            let cleaned = s.replace(grp_sep, "").replace(dec_sep, ".");
            match cleaned.parse::<f64>() {
                Ok(n) => num_or_err(n / 100f64.powi(pcts as i32)),
                Err(_) => EvalValue::Error("#VALUE!".into()),
            }
        }
        "TEXT" => {
            if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
            let fmt = match args[1].to_text() { Ok(v) => v, Err(e) => return e };
            match args[0].as_scalar() {
                EvalValue::Text(s) => EvalValue::Text(s),
                EvalValue::Error(e) => EvalValue::Error(e),
                other => {
                    let n = match other.to_number() { Ok(v) => v, Err(e) => return e };
                    if date::classify_format_code(&fmt).is_some() {
                        match format_date_text(n, &fmt, date_1904) { Some(s) => EvalValue::Text(s), None => EvalValue::Error("#VALUE!".into()) }
                    } else { EvalValue::Text(format_number_text(n, &fmt)) }
                }
            }
        }
        _ => unreachable!(),
    }
}

// ---------------------------------------------------------------------------
// SUBTOTAL / AGGREGATE Statistical Core
// ---------------------------------------------------------------------------

pub(crate) fn aggregate_values(func_num: i32, vals: &[EvalValue], ignore_errors: bool, k_opt: Option<f64>) -> EvalValue {
    let mut nums = Vec::new();
    let mut non_empty = 0usize;
    for v in vals {
        match v {
            EvalValue::Error(_) => if !ignore_errors { return v.clone(); },
            EvalValue::Number(n) => { nums.push(*n); non_empty += 1; }
            EvalValue::Empty | EvalValue::Omitted => {}
            _ => non_empty += 1,
        }
    }
    let mean = || nums.iter().sum::<f64>() / nums.len() as f64;
    let var = |sample: bool| -> EvalValue {
        let denom = if sample { nums.len().saturating_sub(1) } else { nums.len() };
        if denom == 0 { return EvalValue::Error("#DIV/0!".into()); }
        let m = mean();
        EvalValue::Number(nums.iter().map(|x| (x - m).powi(2)).sum::<f64>() / denom as f64)
    };
    match func_num {
        1 => if nums.is_empty() { EvalValue::Error("#DIV/0!".into()) } else { EvalValue::Number(mean()) },
        2 => EvalValue::Number(nums.len() as f64),
        3 => EvalValue::Number(non_empty as f64),
        4 => EvalValue::Number(nums.iter().copied().reduce(f64::max).unwrap_or(0.0)),
        5 => EvalValue::Number(nums.iter().copied().reduce(f64::min).unwrap_or(0.0)),
        6 => EvalValue::Number(if nums.is_empty() { 0.0 } else { nums.iter().product() }),
        7 => match var(true) { EvalValue::Number(v) => EvalValue::Number(v.sqrt()), e => e },
        8 => match var(false) { EvalValue::Number(v) => EvalValue::Number(v.sqrt()), e => e },
        9 => EvalValue::Number(nums.iter().sum()),
        10 => var(true),
        11 => var(false),
        12 => {
            if nums.is_empty() { return EvalValue::Error("#NUM!".into()); }
            nums.sort_by(f64::total_cmp);
            let m = nums.len() / 2;
            EvalValue::Number(if nums.len() % 2 == 1 { nums[m] } else { 0.5 * (nums[m - 1] + nums[m]) })
        }
        14 | 15 => {
            let Some(k) = k_opt else { return EvalValue::Error("#VALUE!".into()); };
            let ki = k.trunc() as usize;
            if ki == 0 || ki > nums.len() { return EvalValue::Error("#NUM!".into()); }
            nums.sort_by(f64::total_cmp);
            EvalValue::Number(if func_num == 14 { nums[nums.len() - ki] } else { nums[ki - 1] })
        }
        16 | 17 => {
            let Some(k) = k_opt else { return EvalValue::Error("#VALUE!".into()); };
            let p = if func_num == 17 { k / 4.0 } else { k };
            if nums.is_empty() || !(0.0..=1.0).contains(&p) { return EvalValue::Error("#NUM!".into()); }
            nums.sort_by(f64::total_cmp);
            let pos = p * (nums.len() - 1) as f64;
            let lo = pos.floor() as usize;
            let hi = pos.ceil() as usize;
            EvalValue::Number(nums[lo] + (pos - lo as f64) * (nums[hi] - nums[lo]))
        }
        _ => EvalValue::Unsupported(format!("AGGREGATE/SUBTOTAL function_num={func_num}")),
    }
}

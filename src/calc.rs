//! Minimal, pull-based Excel formula calculation engine ("Weg B").
//!
//! Architecture:
//! - Compact tokenizer + Pratt parser (~180 LOC) supporting A1/range/cross-sheet refs,
//!   structured table refs (`[@Netto]`, `Aufträge[Netto]`), operators, and function calls.
//! - Pull-based DFS evaluator with memoization + cycle detection (no heavy incremental graph).
//! - Errors are first-class values (`#DIV/0!`, `#VALUE!`, `#N/A`, `#REF!`, `#NAME?`).
//! - Honest partial evaluation: unknown functions return `Unsupported(name)` and propagate
//!   cleanly, leaving affected cells `stale = true` with `fullCalcOnLoad="1"`.

use crate::coord::{CellRef, RangeRef};
use crate::date;
use crate::error::Result;
use crate::workbook::{CellValue, TableMeta, Workbook};
use std::collections::{BTreeSet, HashMap, HashSet};

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CalcIssue { pub sheet: String, pub cell_ref: String, pub reason: String }

#[derive(Debug, Clone, Default)]
pub struct CalcReport { pub evaluated: usize, pub unsupported: Vec<CalcIssue>, pub errors: Vec<CalcIssue>, pub cycles: Vec<CalcIssue> }

#[derive(Debug, Clone)]
enum EvalValue { Empty, Number(f64), Text(String), Bool(bool), Error(String), Range(Vec<Vec<EvalValue>>), Unsupported(String), Cycle }

impl EvalValue {
    fn as_scalar(&self) -> EvalValue {
        match self { EvalValue::Range(rows) => rows.first().and_then(|r| r.first()).cloned().unwrap_or(EvalValue::Empty), other => other.clone() }
    }

    fn to_number(&self) -> std::result::Result<f64, EvalValue> {
        match self.as_scalar() {
            EvalValue::Empty => Ok(0.0), EvalValue::Number(n) => Ok(n), EvalValue::Bool(b) => Ok(if b { 1.0 } else { 0.0 }),
            EvalValue::Text(s) => s.trim().parse::<f64>().map_err(|_| EvalValue::Error("#VALUE!".into())),
            err @ (EvalValue::Error(_) | EvalValue::Unsupported(_) | EvalValue::Cycle) => Err(err), EvalValue::Range(_) => unreachable!()
        }
    }

    fn to_bool(&self) -> std::result::Result<bool, EvalValue> {
        match self.as_scalar() {
            EvalValue::Empty => Ok(false),
            EvalValue::Bool(b) => Ok(b),
            EvalValue::Number(n) => Ok(n != 0.0),
            EvalValue::Text(s) => {
                if s.eq_ignore_ascii_case("TRUE") { Ok(true) }
                else if s.eq_ignore_ascii_case("FALSE") { Ok(false) }
                else { Err(EvalValue::Error("#VALUE!".into())) }
            }
            err @ (EvalValue::Error(_) | EvalValue::Unsupported(_) | EvalValue::Cycle) => Err(err),
            EvalValue::Range(_) => unreachable!(),
        }
    }

    fn to_text(&self) -> std::result::Result<String, EvalValue> {
        match self.as_scalar() {
            EvalValue::Empty => Ok(String::new()), EvalValue::Text(s) => Ok(s),
            EvalValue::Number(n) => Ok(if n.fract() == 0.0 && n.abs() < 1e15 { format!("{}", n as i64) } else { format!("{n}") }),
            EvalValue::Bool(b) => Ok(if b { "TRUE".into() } else { "FALSE".into() }),
            err @ (EvalValue::Error(_) | EvalValue::Unsupported(_) | EvalValue::Cycle) => Err(err), EvalValue::Range(_) => unreachable!()
        }
    }

    fn flatten_scalars(&self, out: &mut Vec<EvalValue>) {
        match self { EvalValue::Range(rows) => { for r in rows { for v in r { out.push(v.clone()); } } } other => out.push(other.clone()) }
    }

    fn from_cell_value(val: &CellValue, date_1904: bool) -> Self {
        match val {
            CellValue::Empty => EvalValue::Empty,
            CellValue::Number(n) => EvalValue::Number(*n),
            CellValue::Text(s) => EvalValue::Text(s.clone()),
            CellValue::Bool(b) => EvalValue::Bool(*b),
            CellValue::Error(e) => EvalValue::Error(e.clone()),
            CellValue::Date { year, month, day } => EvalValue::Number(date::ymdhms_to_serial(*year, *month, *day, 0, 0, 0, date_1904)),
            CellValue::DateTime { year, month, day, hour, minute, second } => {
                EvalValue::Number(date::ymdhms_to_serial(*year, *month, *day, *hour, *minute, *second, date_1904))
            }
        }
    }

    fn to_cell_value(&self) -> Option<CellValue> {
        match self.as_scalar() {
            EvalValue::Empty => Some(CellValue::Empty),
            EvalValue::Number(n) => { if n.is_finite() { Some(CellValue::Number(n)) } else { Some(CellValue::Error("#NUM!".into())) } }
            EvalValue::Text(s) => Some(CellValue::Text(s)), EvalValue::Bool(b) => Some(CellValue::Bool(b)), EvalValue::Error(e) => Some(CellValue::Error(e)),
            EvalValue::Unsupported(_) | EvalValue::Cycle | EvalValue::Range(_) => None
        }
    }
}

// ---------------------------------------------------------------------------
// AST & Tokenizer / Pratt Parser
// ---------------------------------------------------------------------------

#[derive(Debug, Clone)]
enum Expr {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(String),
    Cell { sheet: Option<String>, coord: CellRef },
    Range { sheet: Option<String>, range: RangeRef },
    /// Whole-column reference: `C:C` or `Aufträge!A:D`.
    ColRange { sheet: Option<String>, start_col: u32, end_col: u32 },
    /// Workbook or sheet-scoped Defined Name (`<definedName>`).
    Name(String),
    /// Structured table reference: `[@Col]` (table=None, this_row=true) or `Table[Col]`.
    TableRef { table: Option<String>, column: String, this_row: bool },
    Unary { op: UnaryOp, expr: Box<Expr> },
    Binary { op: BinOp, left: Box<Expr>, right: Box<Expr> },
    Call { name: String, args: Vec<Expr> },
}

#[derive(Debug, Clone, Copy)]
enum UnaryOp { Plus, Neg, Percent }

#[derive(Debug, Clone, Copy)]
enum BinOp { Add, Sub, Mul, Div, Pow, Concat, Eq, Ne, Lt, Le, Gt, Ge }

#[derive(Debug, Clone, PartialEq)]
enum Tok {
    Number(f64),
    Text(String),
    Ident(String),
    QuotedSheet(String),
    Error(String),
    Bracket(String), // raw `[...]` content
    Plus,
    Minus,
    Star,
    Slash,
    Caret,
    Amp,
    Percent,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    LParen,
    RParen,
    Comma,
    Colon,
    Bang,
    Eof,
}

fn tokenize(input: &str) -> std::result::Result<Vec<Tok>, String> {
    let s = input.trim().strip_prefix('=').unwrap_or(input.trim());
    let chars: Vec<char> = s.chars().collect();
    let mut i = 0;
    let mut out = Vec::new();

    while i < chars.len() {
        let ch = chars[i];
        if ch.is_whitespace() { i += 1; continue; }
        match ch {
            '+' => {
                out.push(Tok::Plus);
                i += 1;
            }
            '-' => {
                out.push(Tok::Minus);
                i += 1;
            }
            '*' => {
                out.push(Tok::Star);
                i += 1;
            }
            '/' => {
                out.push(Tok::Slash);
                i += 1;
            }
            '^' => {
                out.push(Tok::Caret);
                i += 1;
            }
            '&' => {
                out.push(Tok::Amp);
                i += 1;
            }
            '%' => {
                out.push(Tok::Percent);
                i += 1;
            }
            '(' => {
                out.push(Tok::LParen);
                i += 1;
            }
            ')' => {
                out.push(Tok::RParen);
                i += 1;
            }
            ',' | ';' => {
                out.push(Tok::Comma);
                i += 1;
            }
            ':' => {
                out.push(Tok::Colon);
                i += 1;
            }
            '!' => {
                out.push(Tok::Bang);
                i += 1;
            }
            '=' => {
                out.push(Tok::Eq);
                i += 1;
            }
            '<' => {
                if i + 1 < chars.len() && chars[i + 1] == '=' {
                    out.push(Tok::Le);
                    i += 2;
                } else if i + 1 < chars.len() && chars[i + 1] == '>' {
                    out.push(Tok::Ne);
                    i += 2;
                } else {
                    out.push(Tok::Lt);
                    i += 1;
                }
            }
            '>' => {
                if i + 1 < chars.len() && chars[i + 1] == '=' {
                    out.push(Tok::Ge);
                    i += 2;
                } else {
                    out.push(Tok::Gt);
                    i += 1;
                }
            }
            '"' => {
                i += 1;
                let mut text = String::new();
                while i < chars.len() {
                    if chars[i] == '"' {
                        if i + 1 < chars.len() && chars[i + 1] == '"' {
                            text.push('"');
                            i += 2;
                        } else { i += 1; break; }
                    } else {
                        text.push(chars[i]);
                        i += 1;
                    }
                }
                out.push(Tok::Text(text));
            }
            '\'' => {
                i += 1;
                let mut name = String::new();
                while i < chars.len() {
                    if chars[i] == '\'' {
                        if i + 1 < chars.len() && chars[i + 1] == '\'' {
                            name.push('\'');
                            i += 2;
                        } else { i += 1; break; }
                    } else {
                        name.push(chars[i]);
                        i += 1;
                    }
                }
                out.push(Tok::QuotedSheet(name));
            }
            '[' => {
                let mut depth = 0usize;
                let mut content = String::new();
                while i < chars.len() {
                    let c = chars[i];
                    if c == '[' { depth += 1; if depth > 1 { content.push(c); } }
                    else if c == ']' {
                        depth -= 1;
                        if depth == 0 { i += 1; break; }
                        content.push(c);
                    } else { content.push(c); }
                    i += 1;
                }
                out.push(Tok::Bracket(content));
            }
            '#' => {
                let start = i;
                i += 1;
                while i < chars.len() && (chars[i].is_ascii_alphanumeric() || matches!(chars[i], '/' | '!' | '?' | '_')) {
                    let c = chars[i];
                    i += 1;
                    if c == '!' || c == '?' { break; }
                }
                let err: String = chars[start..i].iter().collect();
                out.push(Tok::Error(err));
            }
            c if c.is_ascii_digit() || (c == '.' && i + 1 < chars.len() && chars[i + 1].is_ascii_digit()) => {
                let start = i;
                while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') { i += 1; }
                if i < chars.len() && (chars[i] == 'e' || chars[i] == 'E') {
                    i += 1;
                    if i < chars.len() && (chars[i] == '+' || chars[i] == '-') { i += 1; }
                    while i < chars.len() && chars[i].is_ascii_digit() { i += 1; }
                }
                let num_str: String = chars[start..i].iter().collect();
                let n: f64 = num_str.parse().map_err(|_| format!("invalid number literal '{num_str}'"))?;
                out.push(Tok::Number(n));
            }
            c if c.is_alphabetic() || c == '_' || c == '$' => {
                let start = i;
                while i < chars.len() && (chars[i].is_alphanumeric() || matches!(chars[i], '_' | '$' | '.')) { i += 1; }
                let ident: String = chars[start..i].iter().collect();
                out.push(Tok::Ident(ident));
            }
            other => return Err(format!("unexpected character '{other}' in formula")),
        }
    }
    out.push(Tok::Eof);
    Ok(out)
}

struct Parser { toks: Vec<Tok>, pos: usize }

impl Parser {
    fn new(toks: Vec<Tok>) -> Self { Self { toks, pos: 0 } }

    fn peek(&self) -> &Tok { self.toks.get(self.pos).unwrap_or(&Tok::Eof) }

    fn peek_next(&self) -> &Tok { self.toks.get(self.pos + 1).unwrap_or(&Tok::Eof) }

    fn bump(&mut self) -> Tok {
        let t = self.peek().clone();
        if self.pos < self.toks.len() { self.pos += 1; }
        t
    }

    fn parse_expr(&mut self, min_bp: u8) -> std::result::Result<Expr, String> {
        let mut lhs = self.parse_prefix()?;

        loop {
            if matches!(self.peek(), Tok::Percent) {
                self.bump();
                lhs = Expr::Unary { op: UnaryOp::Percent, expr: Box::new(lhs) };
                continue;
            }

            let Some((op, l_bp, r_bp)) = infix_binding_power(self.peek()) else { break; };
            if l_bp < min_bp { break; }
            self.bump();
            let rhs = self.parse_expr(r_bp)?;
            lhs = Expr::Binary { op, left: Box::new(lhs), right: Box::new(rhs) };
        }
        Ok(lhs)
    }

    fn parse_prefix(&mut self) -> std::result::Result<Expr, String> {
        match self.bump() {
            Tok::Number(n) => Ok(Expr::Number(n)),
            Tok::Text(s) => Ok(Expr::Text(s)),
            Tok::Error(e) => Ok(Expr::Error(e)),
            Tok::Plus => { let rhs = self.parse_expr(70)?; Ok(Expr::Unary { op: UnaryOp::Plus, expr: Box::new(rhs) }) }
            Tok::Minus => { let rhs = self.parse_expr(70)?; Ok(Expr::Unary { op: UnaryOp::Neg, expr: Box::new(rhs) }) }
            Tok::LParen => {
                let inner = self.parse_expr(0)?;
                if !matches!(self.bump(), Tok::RParen) { return Err("expected ')'".into()); }
                Ok(inner)
            }
            Tok::Bracket(content) => parse_structured_ref(None, &content),
            Tok::QuotedSheet(sheet) => {
                if !matches!(self.bump(), Tok::Bang) { return Err(format!("expected '!' after sheet '{sheet}'")); }
                self.parse_ref_after_sheet(Some(sheet))
            }
            Tok::Ident(ident) => {
                // Sheet-qualified reference: `Sheet1!A1:B2`
                if matches!(self.peek(), Tok::Bang) { self.bump(); return self.parse_ref_after_sheet(Some(ident)); }
                // Structured table reference: `Aufträge[Netto]`
                if let Tok::Bracket(content) = self.peek().clone() { self.bump(); return parse_structured_ref(Some(ident), &content); }
                // Function call: `SUM(...)`
                if matches!(self.peek(), Tok::LParen) {
                    self.bump();
                    let mut args = Vec::new();
                    if !matches!(self.peek(), Tok::RParen) {
                        loop { args.push(self.parse_expr(0)?); if matches!(self.peek(), Tok::Comma) { self.bump(); } else { break; } }
                    }
                    if !matches!(self.bump(), Tok::RParen) { return Err(format!("expected ')' closing {ident}(...)")); }
                    return Ok(Expr::Call { name: ident.to_ascii_uppercase(), args });
                }
                // Boolean literals
                if ident.eq_ignore_ascii_case("TRUE") { return Ok(Expr::Bool(true)); }
                if ident.eq_ignore_ascii_case("FALSE") { return Ok(Expr::Bool(false)); }
                // Cell or range reference (`A1` or `A1:C10`)
                self.finish_cell_or_range(None, &ident)
            }
            other => Err(format!("unexpected token {other:?}")),
        }
    }

    fn parse_ref_after_sheet(&mut self, sheet: Option<String>) -> std::result::Result<Expr, String> {
        match self.bump() {
            Tok::Ident(ident) => self.finish_cell_or_range(sheet, &ident), other => Err(format!("expected cell reference after '!', got {other:?}"))
        }
    }

    fn finish_cell_or_range(&mut self, sheet: Option<String>, first: &str) -> std::result::Result<Expr, String> {
        // Whole-column range such as `C:C`, `$A:$D`, or `Aufträge!A:D`.
        if matches!(self.peek(), Tok::Colon) && matches!(self.peek_next(), Tok::Ident(_)) {
            if let Ok(c1) = CellRef::parse_col(first) {
                self.bump();
                if let Tok::Ident(second) = self.bump() {
                    let c2 = CellRef::parse_col(&second).map_err(|_| format!("invalid column range end '{second}'"))?;
                    return Ok(Expr::ColRange { sheet, start_col: c1.min(c2), end_col: c1.max(c2) });
                }
            }
        }

        if let Ok(start) = CellRef::parse(first) {
            if matches!(self.peek(), Tok::Colon) && matches!(self.peek_next(), Tok::Ident(_)) {
                self.bump();
                if let Tok::Ident(second) = self.bump() {
                    let end = CellRef::parse(&second).map_err(|_| format!("invalid range end '{second}'"))?;
                    return Ok(Expr::Range { sheet, range: RangeRef::new(start, end) });
                }
            }
            return Ok(Expr::Cell { sheet, coord: start });
        }

        // Unqualified non-cell identifier -> Defined Name (`<definedName>`).
        if sheet.is_none() { return Ok(Expr::Name(first.to_string())); }

        Err(format!("unsupported identifier '{first}'"))
    }
}

fn infix_binding_power(tok: &Tok) -> Option<(BinOp, u8, u8)> {
    Some(match tok {
        Tok::Eq => (BinOp::Eq, 10, 11),
        Tok::Ne => (BinOp::Ne, 10, 11),
        Tok::Lt => (BinOp::Lt, 10, 11),
        Tok::Le => (BinOp::Le, 10, 11),
        Tok::Gt => (BinOp::Gt, 10, 11),
        Tok::Ge => (BinOp::Ge, 10, 11),
        Tok::Amp => (BinOp::Concat, 20, 21),
        Tok::Plus => (BinOp::Add, 30, 31),
        Tok::Minus => (BinOp::Sub, 30, 31),
        Tok::Star => (BinOp::Mul, 40, 41),
        Tok::Slash => (BinOp::Div, 40, 41),
        Tok::Caret => (BinOp::Pow, 60, 59), // right-associative
        _ => return None,
    })
}

/// Parse Excel structured table references such as `[@Netto]`, `Aufträge[Netto]`,
/// `Aufträge[[#This Row],[Netto]]`, or `Aufträge[[#Data],[Netto]]`.
fn parse_structured_ref(table: Option<String>, raw_inside: &str) -> std::result::Result<Expr, String> {
    let s = raw_inside.trim();
    if let Some(rest) = s.strip_prefix('@') {
        let col = rest.trim().trim_matches(|c| c == '[' || c == ']').to_string();
        return Ok(Expr::TableRef { table, column: col, this_row: true });
    }
    if s.contains("[#This Row]") || s.contains("[#This row]") {
        let col = s.rsplit(',').next().unwrap_or("").trim().trim_matches(|c| c == '[' || c == ']').to_string();
        return Ok(Expr::TableRef { table, column: col, this_row: true });
    }
    if s.contains("[#Data]") {
        let col = s.rsplit(',').next().unwrap_or("").trim().trim_matches(|c| c == '[' || c == ']').to_string();
        return Ok(Expr::TableRef { table, column: col, this_row: false });
    }
    if s.starts_with('#') { return Err(format!("unsupported structured table selector '[{s}]'")); }
    let col = s.trim_matches(|c| c == '[' || c == ']').to_string();
    Ok(Expr::TableRef { table, column: col, this_row: false })
}

fn parse_formula(formula: &str) -> std::result::Result<Expr, String> {
    let toks = tokenize(formula)?;
    let mut parser = Parser::new(toks);
    let expr = parser.parse_expr(0)?;
    if !matches!(parser.peek(), Tok::Eof) { return Err(format!("trailing tokens starting at {:?}", parser.peek())); }
    Ok(expr)
}

// ---------------------------------------------------------------------------
// Pull-Based Memoized Evaluator
// ---------------------------------------------------------------------------

struct Evaluator<'a> {
    wb: &'a Workbook, date_1904: bool, tables: Vec<TableMeta>, formulas: HashMap<(String, CellRef), String>, memo: HashMap<(String, CellRef), EvalValue>,
    visiting: HashSet<(String, CellRef)>, visiting_names: HashSet<String>
}

impl<'a> Evaluator<'a> {
    fn new(wb: &'a Workbook, formula_cells: &[(String, CellRef, String)]) -> Result<Self> {
        let mut formulas = HashMap::with_capacity(formula_cells.len());
        for (sheet, coord, f) in formula_cells { formulas.insert((sheet.clone(), *coord), f.clone()); }
        Ok(Self { wb, date_1904: wb.is_date_1904(), tables: wb.tables()?, formulas, memo: HashMap::new(), visiting: HashSet::new(),
            visiting_names: HashSet::new() })
    }

    fn eval_cell(&mut self, sheet: &str, coord: CellRef) -> EvalValue {
        let key = (sheet.to_string(), coord);
        if let Some(cached) = self.memo.get(&key) { return cached.clone(); }
        if !self.visiting.insert(key.clone()) { return EvalValue::Cycle; }

        let val = if let Some(formula) = self.formulas.get(&key).cloned() {
            match parse_formula(&formula) { Ok(ast) => self.eval_expr(&ast, sheet, coord), Err(reason) => EvalValue::Unsupported(reason) }
        } else {
            match self.wb.get_cell_by_ref(sheet, coord) {
                Ok(info) => EvalValue::from_cell_value(&info.value, self.date_1904), Err(_) => EvalValue::Error("#REF!".into())
            }
        };

        self.visiting.remove(&key);
        self.memo.insert(key, val.clone());
        val
    }

    fn eval_expr(&mut self, expr: &Expr, current_sheet: &str, current_cell: CellRef) -> EvalValue {
        match expr {
            Expr::Number(n) => EvalValue::Number(*n),
            Expr::Text(s) => EvalValue::Text(s.clone()),
            Expr::Bool(b) => EvalValue::Bool(*b),
            Expr::Error(e) => EvalValue::Error(e.clone()),
            Expr::Cell { sheet, coord } => { let target_sheet = sheet.as_deref().unwrap_or(current_sheet); self.eval_cell(target_sheet, *coord) }
            Expr::Range { sheet, range } => { let target_sheet = sheet.as_deref().unwrap_or(current_sheet); self.eval_range(target_sheet, *range) }
            Expr::ColRange { sheet, start_col, end_col } => {
                let target_sheet = sheet.as_deref().unwrap_or(current_sheet);
                self.eval_col_range(target_sheet, *start_col, *end_col)
            }
            Expr::Name(name) => self.eval_defined_name(name, current_sheet, current_cell),
            Expr::TableRef { table, column, this_row } => self.eval_table_ref(table.as_deref(), column, *this_row, current_sheet, current_cell),
            Expr::Unary { op, expr } => {
                let v = self.eval_expr(expr, current_sheet, current_cell);
                match v.to_number() {
                    Ok(n) => match op {
                        UnaryOp::Plus => EvalValue::Number(n), UnaryOp::Neg => EvalValue::Number(-n), UnaryOp::Percent => EvalValue::Number(n / 100.0)
                    },
                    Err(e) => e,
                }
            }
            Expr::Binary { op, left, right } => {
                let l = self.eval_expr(left, current_sheet, current_cell);
                let r = self.eval_expr(right, current_sheet, current_cell);
                eval_binary(*op, l, r)
            }
            Expr::Call { name, args } => self.eval_function(name, args, current_sheet, current_cell),
        }
    }

    fn eval_col_range(&mut self, sheet: &str, start_col: u32, end_col: u32) -> EvalValue {
        let max_row = match self.wb.sheet_max_row(sheet) {
            Ok(0) => return EvalValue::Range(Vec::new()), Ok(r) => r, Err(_) => return EvalValue::Error("#REF!".into())
        };
        let range = RangeRef { start: CellRef { row: 1, col: start_col }, end: CellRef { row: max_row, col: end_col } };
        self.eval_range(sheet, range)
    }

    fn eval_defined_name(&mut self, name: &str, current_sheet: &str, current_cell: CellRef) -> EvalValue {
        let Some(formula) = self.wb.resolve_defined_name(name, current_sheet) else { return EvalValue::Error("#NAME?".into()); };
        let key = name.to_ascii_uppercase();
        if !self.visiting_names.insert(key.clone()) { return EvalValue::Cycle; }
        let val = match parse_formula(&formula) { Ok(ast) => self.eval_expr(&ast, current_sheet, current_cell), Err(reason) => EvalValue::Unsupported(reason) };
        self.visiting_names.remove(&key);
        val
    }

    fn eval_range(&mut self, sheet: &str, range: RangeRef) -> EvalValue {
        let mut grid = Vec::with_capacity((range.end.row - range.start.row + 1) as usize);
        for r in range.start.row..=range.end.row {
            let mut row = Vec::with_capacity((range.end.col - range.start.col + 1) as usize);
            for c in range.start.col..=range.end.col {
                let v = self.eval_cell(sheet, CellRef { row: r, col: c });
                if matches!(v, EvalValue::Cycle | EvalValue::Unsupported(_)) { return v; }
                row.push(v);
            }
            grid.push(row);
        }
        EvalValue::Range(grid)
    }

    fn eval_table_ref(&mut self, table_name: Option<&str>, column: &str, this_row: bool, current_sheet: &str, current_cell: CellRef) -> EvalValue {
        let meta = match table_name {
            Some(name) => self.tables.iter().find(|t| t.name.eq_ignore_ascii_case(name) || t.display_name.eq_ignore_ascii_case(name)).cloned(),
            None => self.tables.iter().find(|t| {
                t.sheet_name == current_sheet && current_cell.row >= t.first_data_row() && current_cell.row <= t.last_data_row()
                    && current_cell.col >= t.range.start.col && current_cell.col <= t.range.end.col
            }).cloned(),
        };

        let Some(meta) = meta else { return EvalValue::Error("#REF!".into()); };
        let Ok(col) = meta.col_index(column) else { return EvalValue::Error("#REF!".into()); };

        if this_row { self.eval_cell(&meta.sheet_name, CellRef { row: current_cell.row, col }) } else {
            let first = meta.first_data_row();
            let last = meta.last_data_row();
            if first > last { return EvalValue::Range(Vec::new()); }
            let range = RangeRef { start: CellRef { row: first, col }, end: CellRef { row: last, col } };
            self.eval_range(&meta.sheet_name, range)
        }
    }

    fn eval_function(&mut self, name: &str, args: &[Expr], sheet: &str, cell: CellRef) -> EvalValue {
        // Lazy / short-circuit functions first (`IF`, `IFERROR`, `IFNA`).
        match name {
            "IF" => {
                if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
                let cond = self.eval_expr(&args[0], sheet, cell);
                match cond.to_bool() {
                    Ok(true) => self.eval_expr(&args[1], sheet, cell),
                    Ok(false) => { if let Some(else_expr) = args.get(2) { self.eval_expr(else_expr, sheet, cell) } else { EvalValue::Bool(false) } } Err(e) => e
                }
            }
            "IFERROR" => {
                if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
                let v = self.eval_expr(&args[0], sheet, cell);
                match v { EvalValue::Error(_) => self.eval_expr(&args[1], sheet, cell), other => other }
            }
            "IFNA" => {
                if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
                let v = self.eval_expr(&args[0], sheet, cell);
                match v { EvalValue::Error(ref code) if code.eq_ignore_ascii_case("#N/A") => self.eval_expr(&args[1], sheet, cell), other => other }
            }
            _ => {
                // Eagerly evaluate arguments for all other built-in functions.
                let mut vals = Vec::with_capacity(args.len());
                for a in args {
                    let v = self.eval_expr(a, sheet, cell);
                    if matches!(v, EvalValue::Cycle | EvalValue::Unsupported(_)) { return v; }
                    vals.push(v);
                }
                dispatch_eager_function(name, &vals)
            }
        }
    }
}

fn eval_binary(op: BinOp, l: EvalValue, r: EvalValue) -> EvalValue {
    let l = l.as_scalar();
    let r = r.as_scalar();
    for v in [&l, &r] { if matches!(v, EvalValue::Cycle | EvalValue::Unsupported(_) | EvalValue::Error(_)) { return v.clone(); } }

    match op {
        BinOp::Concat => match (l.to_text(), r.to_text()) { (Ok(a), Ok(b)) => EvalValue::Text(format!("{a}{b}")), (Err(e), _) | (_, Err(e)) => e },
        BinOp::Add | BinOp::Sub | BinOp::Mul | BinOp::Div | BinOp::Pow => {
            let (Ok(a), Ok(b)) = (l.to_number(), r.to_number()) else { return EvalValue::Error("#VALUE!".into()); };
            match op {
                BinOp::Add => EvalValue::Number(a + b), BinOp::Sub => EvalValue::Number(a - b), BinOp::Mul => EvalValue::Number(a * b),
                BinOp::Div => { if b == 0.0 { EvalValue::Error("#DIV/0!".into()) } else { EvalValue::Number(a / b) } }
                BinOp::Pow => EvalValue::Number(a.powf(b)), _ => unreachable!()
            }
        }
        BinOp::Eq | BinOp::Ne | BinOp::Lt | BinOp::Le | BinOp::Gt | BinOp::Ge => {
            let cmp = compare_excel(&l, &r);
            let res = match op {
                BinOp::Eq => cmp == 0, BinOp::Ne => cmp != 0, BinOp::Lt => cmp < 0, BinOp::Le => cmp <= 0, BinOp::Gt => cmp > 0, BinOp::Ge => cmp >= 0,
                _ => unreachable!()
            };
            EvalValue::Bool(res)
        }
    }
}

/// Excel comparison semantics (case-insensitive text, type rank: Number < Text < Bool).
fn compare_excel(a: &EvalValue, b: &EvalValue) -> i8 {
    match (a, b) {
        (EvalValue::Empty, EvalValue::Empty) => 0, (EvalValue::Empty, EvalValue::Number(n)) => 0.0f64.total_cmp(n) as i8,
        (EvalValue::Number(n), EvalValue::Empty) => n.total_cmp(&0.0) as i8, (EvalValue::Empty, EvalValue::Text(s)) => "".cmp(s.as_str()) as i8,
        (EvalValue::Text(s), EvalValue::Empty) => s.as_str().cmp("") as i8, (EvalValue::Empty, EvalValue::Bool(v)) => false.cmp(v) as i8,
        (EvalValue::Bool(v), EvalValue::Empty) => v.cmp(&false) as i8,
        (EvalValue::Number(x), EvalValue::Number(y)) => { if (x - y).abs() < 1e-12 { 0 } else if x < y { -1 } else { 1 } }
        (EvalValue::Text(x), EvalValue::Text(y)) => x.to_lowercase().cmp(&y.to_lowercase()) as i8, (EvalValue::Bool(x), EvalValue::Bool(y)) => x.cmp(y) as i8,
        _ => type_rank(a).cmp(&type_rank(b)) as i8
    }
}

fn type_rank(v: &EvalValue) -> u8 { match v { EvalValue::Number(_) | EvalValue::Empty => 0, EvalValue::Text(_) => 1, EvalValue::Bool(_) => 2, _ => 3 } }

fn dispatch_eager_function(name: &str, args: &[EvalValue]) -> EvalValue {
    match name {
        "TRUE" => EvalValue::Bool(true),
        "FALSE" => EvalValue::Bool(false),
        "SUM" => {
            let mut sum = 0.0;
            for arg in args {
                match arg {
                    EvalValue::Range(rows) => {
                        for r in rows {
                            for cell in r { match cell { EvalValue::Number(n) => sum += n, EvalValue::Error(_) => return cell.clone(), _ => {} } }
                        }
                    }
                    other => match other.to_number() { Ok(n) => sum += n, Err(e) => return e },
                }
            }
            EvalValue::Number(sum)
        }
        "PRODUCT" => {
            let mut prod = 1.0;
            let mut seen = false;
            for arg in args {
                let mut flat = Vec::new();
                arg.flatten_scalars(&mut flat);
                for cell in flat {
                    match cell {
                        EvalValue::Number(n) => {
                            prod *= n;
                            seen = true;
                        }
                        EvalValue::Error(_) => return cell,
                        _ => {}
                    }
                }
            }
            EvalValue::Number(if seen { prod } else { 0.0 })
        }
        "AVERAGE" => {
            let (mut sum, mut count) = (0.0, 0usize);
            for arg in args {
                let mut flat = Vec::new();
                arg.flatten_scalars(&mut flat);
                for cell in flat {
                    match cell {
                        EvalValue::Number(n) => {
                            sum += n;
                            count += 1;
                        }
                        EvalValue::Error(_) => return cell,
                        _ => {}
                    }
                }
            }
            if count == 0 { EvalValue::Error("#DIV/0!".into()) } else { EvalValue::Number(sum / count as f64) }
        }
        "MIN" | "MAX" => {
            let mut acc: Option<f64> = None;
            for arg in args {
                let mut flat = Vec::new();
                arg.flatten_scalars(&mut flat);
                for cell in flat {
                    match cell {
                        EvalValue::Number(n) => { acc = Some(match acc { None => n, Some(cur) if name == "MIN" => cur.min(n), Some(cur) => cur.max(n) }); }
                        EvalValue::Error(_) => return cell, _ => {}
                    }
                }
            }
            EvalValue::Number(acc.unwrap_or(0.0))
        }
        "COUNT" => {
            let mut count = 0usize;
            for arg in args {
                let mut flat = Vec::new();
                arg.flatten_scalars(&mut flat);
                for cell in flat { if matches!(cell, EvalValue::Number(_)) { count += 1; } }
            }
            EvalValue::Number(count as f64)
        }
        "COUNTA" => {
            let mut count = 0usize;
            for arg in args {
                let mut flat = Vec::new();
                arg.flatten_scalars(&mut flat);
                for cell in flat { if !matches!(cell, EvalValue::Empty) { count += 1; } }
            }
            EvalValue::Number(count as f64)
        }
        "ABS" => match args.first().map(EvalValue::to_number) {
            Some(Ok(n)) => EvalValue::Number(n.abs()), Some(Err(e)) => e, None => EvalValue::Error("#VALUE!".into())
        },
        "INT" => match args.first().map(EvalValue::to_number) {
            Some(Ok(n)) => EvalValue::Number(n.floor()), Some(Err(e)) => e, None => EvalValue::Error("#VALUE!".into())
        },
        "ROUND" => {
            if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
            match (args[0].to_number(), args[1].to_number()) {
                (Ok(n), Ok(digits)) => { let factor = 10f64.powi(digits.trunc() as i32); EvalValue::Number((n * factor).round() / factor) }
                (Err(e), _) | (_, Err(e)) => e,
            }
        }
        "MOD" => {
            if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
            match (args[0].to_number(), args[1].to_number()) {
                (Ok(_), Ok(d)) if d == 0.0 => EvalValue::Error("#DIV/0!".into()), (Ok(n), Ok(d)) => EvalValue::Number(n - d * (n / d).floor()),
                (Err(e), _) | (_, Err(e)) => e
            }
        }
        "AND" => {
            let mut flat = Vec::new();
            for a in args { a.flatten_scalars(&mut flat); }
            let mut any = false;
            for v in flat {
                match v {
                    EvalValue::Empty => {} EvalValue::Error(_) => return v,
                    other => match other.to_bool() { Ok(false) => return EvalValue::Bool(false), Ok(true) => any = true, Err(e) => return e }
                }
            }
            if any { EvalValue::Bool(true) } else { EvalValue::Error("#VALUE!".into()) }
        }
        "OR" => {
            let mut flat = Vec::new();
            for a in args { a.flatten_scalars(&mut flat); }
            let mut any = false;
            for v in flat {
                match v {
                    EvalValue::Empty => {} EvalValue::Error(_) => return v,
                    other => match other.to_bool() { Ok(true) => return EvalValue::Bool(true), Ok(false) => any = true, Err(e) => return e }
                }
            }
            if any { EvalValue::Bool(false) } else { EvalValue::Error("#VALUE!".into()) }
        }
        "NOT" => match args.first().map(EvalValue::to_bool) {
            Some(Ok(b)) => EvalValue::Bool(!b), Some(Err(e)) => e, None => EvalValue::Error("#VALUE!".into())
        },
        "ISBLANK" => EvalValue::Bool(matches!(args.first().map(EvalValue::as_scalar), Some(EvalValue::Empty))),
        "ISERROR" => EvalValue::Bool(matches!(args.first().map(EvalValue::as_scalar), Some(EvalValue::Error(_)))),
        "ISNUMBER" => EvalValue::Bool(matches!(args.first().map(EvalValue::as_scalar), Some(EvalValue::Number(_)))),
        "ISTEXT" => EvalValue::Bool(matches!(args.first().map(EvalValue::as_scalar), Some(EvalValue::Text(_)))),
        "CONCAT" | "CONCATENATE" => {
            let mut out = String::new();
            for arg in args {
                let mut flat = Vec::new();
                arg.flatten_scalars(&mut flat);
                for v in flat { match v.to_text() { Ok(t) => out.push_str(&t), Err(e) => return e } }
            }
            EvalValue::Text(out)
        }
        "LEN" => match args.first().map(EvalValue::to_text) {
            Some(Ok(s)) => EvalValue::Number(s.chars().count() as f64), Some(Err(e)) => e, None => EvalValue::Error("#VALUE!".into())
        },
        "TRIM" => match args.first().map(EvalValue::to_text) {
            Some(Ok(s)) => EvalValue::Text(s.split_whitespace().collect::<Vec<_>>().join(" ")), Some(Err(e)) => e, None => EvalValue::Error("#VALUE!".into())
        },
        "UPPER" => match args.first().map(EvalValue::to_text) {
            Some(Ok(s)) => EvalValue::Text(s.to_uppercase()), Some(Err(e)) => e, None => EvalValue::Error("#VALUE!".into())
        },
        "LOWER" => match args.first().map(EvalValue::to_text) {
            Some(Ok(s)) => EvalValue::Text(s.to_lowercase()), Some(Err(e)) => e, None => EvalValue::Error("#VALUE!".into())
        },
        "LEFT" | "RIGHT" => {
            let Some(Ok(s)) = args.first().map(EvalValue::to_text) else { return EvalValue::Error("#VALUE!".into()); };
            let n = match args.get(1) {
                None => 1usize, Some(v) => match v.to_number() { Ok(x) if x >= 0.0 => x.trunc() as usize, _ => return EvalValue::Error("#VALUE!".into()) }
            };
            let chars: Vec<char> = s.chars().collect();
            let slice = if name == "LEFT" { &chars[..n.min(chars.len())] } else { let start = chars.len().saturating_sub(n); &chars[start..] };
            EvalValue::Text(slice.iter().collect())
        }
        "SUMIF" => eval_sumif(args),
        "SUMIFS" => eval_sumifs(args),
        "SUMPRODUCT" => eval_sumproduct(args),
        "COUNTIF" => eval_countif(args),
        "COUNTIFS" => eval_countifs(args),
        "VLOOKUP" => eval_vlookup(args),
        "XLOOKUP" => eval_xlookup(args),
        "MATCH" => eval_match(args),
        "INDEX" => eval_index(args),
        other => EvalValue::Unsupported(format!("unsupported Excel function '{other}'")),
    }
}

fn eval_sumif(args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
    let mut crit_vals = Vec::new();
    args[0].flatten_scalars(&mut crit_vals);
    let mut sum_vals = Vec::new();
    args.get(2).unwrap_or(&args[0]).flatten_scalars(&mut sum_vals);
    let criteria = args[1].as_scalar();
    let mut total = 0.0;
    for (c, s) in crit_vals.iter().zip(sum_vals.iter()) { if matches_criteria(c, &criteria) { if let EvalValue::Number(n) = s { total += n; } } }
    EvalValue::Number(total)
}

fn eval_sumifs(args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() % 2 == 0 { return EvalValue::Error("#VALUE!".into()); }
    let mut sum_vals = Vec::new();
    args[0].flatten_scalars(&mut sum_vals);
    let mut pairs = Vec::new();
    for chunk in args[1..].chunks(2) {
        let mut range_vals = Vec::new();
        chunk[0].flatten_scalars(&mut range_vals);
        if range_vals.len() != sum_vals.len() { return EvalValue::Error("#VALUE!".into()); }
        pairs.push((range_vals, chunk[1].as_scalar()));
    }
    let mut total = 0.0;
    for (idx, s) in sum_vals.iter().enumerate() {
        if pairs.iter().all(|(rv, crit)| matches_criteria(&rv[idx], crit)) { if let EvalValue::Number(n) = s { total += n; } }
    }
    EvalValue::Number(total)
}

fn eval_countif(args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 { return EvalValue::Error("#VALUE!".into()); }
    let mut vals = Vec::new();
    args[0].flatten_scalars(&mut vals);
    let criteria = args[1].as_scalar();
    let count = vals.iter().filter(|v| matches_criteria(v, &criteria)).count();
    EvalValue::Number(count as f64)
}

fn eval_countifs(args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() % 2 != 0 { return EvalValue::Error("#VALUE!".into()); }
    let mut pairs = Vec::new();
    let mut expected_len = None;
    for chunk in args.chunks(2) {
        let mut vals = Vec::new();
        chunk[0].flatten_scalars(&mut vals);
        if let Some(len) = expected_len { if vals.len() != len { return EvalValue::Error("#VALUE!".into()); } }
        else { expected_len = Some(vals.len()); }
        pairs.push((vals, chunk[1].as_scalar()));
    }
    let len = expected_len.unwrap_or(0);
    let count = (0..len).filter(|&i| pairs.iter().all(|(rv, crit)| matches_criteria(&rv[i], crit))).count();
    EvalValue::Number(count as f64)
}

fn matches_criteria(val: &EvalValue, criteria: &EvalValue) -> bool {
    if let EvalValue::Text(s) = criteria {
        let trimmed = s.trim();
        for (prefix, op) in [(">=", BinOp::Ge), ("<=", BinOp::Le), ("<>", BinOp::Ne), (">", BinOp::Gt), ("<", BinOp::Lt), ("=", BinOp::Eq)] {
            if let Some(rest) = trimmed.strip_prefix(prefix) {
                let rhs = if let Ok(n) = rest.trim().parse::<f64>() { EvalValue::Number(n) } else { EvalValue::Text(rest.to_string()) };
                return matches!(eval_binary(op, val.clone(), rhs), EvalValue::Bool(true));
            }
        }
    }
    compare_excel(val, criteria) == 0
}

fn eval_vlookup(args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 4 { return EvalValue::Error("#VALUE!".into()); }
    let needle = args[0].as_scalar();
    let EvalValue::Range(ref rows) = args[1] else { return EvalValue::Error("#VALUE!".into()); };
    let Ok(col_idx) = args[2].to_number() else { return EvalValue::Error("#VALUE!".into()); };
    let col_idx = col_idx.trunc() as isize;
    if col_idx < 1 { return EvalValue::Error("#VALUE!".into()); }
    let exact = match args.get(3) { Some(v) => matches!(v.to_bool(), Ok(false)), None => false };
    if !exact { return EvalValue::Unsupported("approximate VLOOKUP (range_lookup=TRUE)".into()); }
    for row in rows {
        if let Some(first) = row.first() {
            if compare_excel(first, &needle) == 0 { return row.get((col_idx - 1) as usize).cloned().unwrap_or_else(|| EvalValue::Error("#REF!".into())); }
        }
    }
    EvalValue::Error("#N/A".into())
}

fn eval_match(args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
    let needle = args[0].as_scalar();
    let match_type = args.get(2).and_then(|v| v.to_number().ok()).map(|n| n.trunc() as i32).unwrap_or(1);
    if match_type != 0 { return EvalValue::Unsupported(format!("MATCH with match_type={match_type}")); }
    let mut vals = Vec::new();
    args[1].flatten_scalars(&mut vals);
    for (idx, v) in vals.iter().enumerate() { if compare_excel(v, &needle) == 0 { return EvalValue::Number((idx + 1) as f64); } }
    EvalValue::Error("#N/A".into())
}

fn eval_index(args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 { return EvalValue::Error("#VALUE!".into()); }
    let EvalValue::Range(ref grid) = args[0] else { return EvalValue::Error("#VALUE!".into()); };
    let Ok(r) = args[1].to_number() else { return EvalValue::Error("#VALUE!".into()); };
    let c = match args.get(2) { Some(v) => match v.to_number() { Ok(n) => n.trunc() as usize, Err(e) => return e }, None => 1 };
    let r = r.trunc() as usize;
    if r == 0 || c == 0 { return EvalValue::Error("#VALUE!".into()); }
    grid.get(r - 1).and_then(|row| row.get(c - 1)).cloned().unwrap_or_else(|| EvalValue::Error("#REF!".into()))
}

fn eval_xlookup(args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 6 { return EvalValue::Error("#VALUE!".into()); }
    let needle = args[0].as_scalar();
    let mut lookup_vals = Vec::new();
    args[1].flatten_scalars(&mut lookup_vals);
    let mut return_vals = Vec::new();
    args[2].flatten_scalars(&mut return_vals);
    if lookup_vals.len() != return_vals.len() { return EvalValue::Error("#VALUE!".into()); }
    let if_not_found = args.get(3).map(EvalValue::as_scalar).unwrap_or_else(|| EvalValue::Error("#N/A".into()));
    let match_mode = args.get(4).and_then(|v| v.to_number().ok()).map(|n| n.trunc() as i32).unwrap_or(0);
    if match_mode != 0 { return EvalValue::Unsupported(format!("XLOOKUP with match_mode={match_mode}")); }
    let search_mode = args.get(5).and_then(|v| v.to_number().ok()).map(|n| n.trunc() as i32).unwrap_or(1);

    let matched_idx = match search_mode {
        1 => lookup_vals.iter().position(|v| compare_excel(v, &needle) == 0), -1 => lookup_vals.iter().rposition(|v| compare_excel(v, &needle) == 0),
        other => { return EvalValue::Unsupported(format!("XLOOKUP with search_mode={other}")); }
    };

    match matched_idx { Some(idx) => return_vals[idx].clone(), None => if_not_found }
}

fn eval_sumproduct(args: &[EvalValue]) -> EvalValue {
    if args.is_empty() { return EvalValue::Error("#VALUE!".into()); }
    let mut arrays: Vec<Vec<EvalValue>> = Vec::with_capacity(args.len());
    let mut expected_len = None;
    for a in args {
        let mut flat = Vec::new();
        a.flatten_scalars(&mut flat);
        if let Some(len) = expected_len { if flat.len() != len { return EvalValue::Error("#VALUE!".into()); } }
        else { expected_len = Some(flat.len()); }
        arrays.push(flat);
    }
    let len = expected_len.unwrap_or(0);
    let mut total = 0.0;
    for i in 0..len {
        let mut prod = 1.0;
        for arr in &arrays {
            match &arr[i] {
                EvalValue::Number(n) => prod *= n, EvalValue::Bool(b) => prod *= if *b { 1.0 } else { 0.0 },
                EvalValue::Empty | EvalValue::Text(_) => prod = 0.0, EvalValue::Error(_) => return arr[i].clone(), other => return other.clone()
            }
        }
        total += prod;
    }
    EvalValue::Number(total)
}

// ---------------------------------------------------------------------------
// Dependency Extraction (bonus for agent impact analysis)
// ---------------------------------------------------------------------------

fn collect_expr_deps(
    wb: &Workbook, expr: &Expr, current_sheet: &str, current_cell: CellRef, tables: &[TableMeta], visiting_names: &mut HashSet<String>,
    out: &mut HashSet<(String, CellRef)>) {
    match expr {
        Expr::Cell { sheet, coord } => { out.insert((sheet.as_deref().unwrap_or(current_sheet).to_string(), *coord)); }
        Expr::Range { sheet, range } => {
            let s = sheet.as_deref().unwrap_or(current_sheet).to_string();
            for r in range.start.row..=range.end.row { for c in range.start.col..=range.end.col { out.insert((s.clone(), CellRef { row: r, col: c })); } }
        }
        Expr::ColRange { sheet, start_col, end_col } => {
            let s = sheet.as_deref().unwrap_or(current_sheet).to_string();
            let max_row = wb.sheet_max_row(&s).unwrap_or(0);
            for r in 1..=max_row { for c in *start_col..=*end_col { out.insert((s.clone(), CellRef { row: r, col: c })); } }
        }
        Expr::Name(name) => {
            let key = name.to_ascii_uppercase();
            if visiting_names.insert(key.clone()) {
                if let Some(formula) = wb.resolve_defined_name(name, current_sheet) {
                    if let Ok(ast) = parse_formula(&formula) { collect_expr_deps(wb, &ast, current_sheet, current_cell, tables, visiting_names, out); }
                }
                visiting_names.remove(&key);
            }
        }
        Expr::TableRef { table, column, this_row } => {
            let meta = match table {
                Some(name) => tables.iter().find(|t| t.name.eq_ignore_ascii_case(name) || t.display_name.eq_ignore_ascii_case(name)),
                None => tables.iter().find(|t| {
                    t.sheet_name == current_sheet && current_cell.row >= t.first_data_row() && current_cell.row <= t.last_data_row()
                        && current_cell.col >= t.range.start.col && current_cell.col <= t.range.end.col
                }),
            };
            if let Some(m) = meta {
                if let Ok(col) = m.col_index(column) {
                    if *this_row { out.insert((m.sheet_name.clone(), CellRef { row: current_cell.row, col })); } else {
                        for r in m.first_data_row()..=m.last_data_row() { out.insert((m.sheet_name.clone(), CellRef { row: r, col })); }
                    }
                }
            }
        }
        Expr::Unary { expr, .. } => collect_expr_deps(wb, expr, current_sheet, current_cell, tables, visiting_names, out),
        Expr::Binary { left, right, .. } => {
            collect_expr_deps(wb, left, current_sheet, current_cell, tables, visiting_names, out);
            collect_expr_deps(wb, right, current_sheet, current_cell, tables, visiting_names, out);
        }
        Expr::Call { args, .. } => { for a in args { collect_expr_deps(wb, a, current_sheet, current_cell, tables, visiting_names, out); } }
        Expr::Number(_) | Expr::Text(_) | Expr::Bool(_) | Expr::Error(_) => {}
    }
}

// ---------------------------------------------------------------------------
// Public Workbook Methods
// ---------------------------------------------------------------------------

impl Workbook {
    /// Recalculate all supported formula cells in-process and write updated `<v>` caches
    /// directly back into the live XML trees.
    ///
    /// Unsupported functions and circular references are reported honestly without guessing
    /// and leave their affected cells marked `stale = true`.
    pub fn recalculate(&self) -> Result<CalcReport> {
        let formula_cells = self.collect_formula_cells()?;
        let mut evaluator = Evaluator::new(self, &formula_cells)?;

        let mut report = CalcReport::default();
        let mut to_write: Vec<(String, CellRef, CellValue)> = Vec::new();
        let mut unsupported_coords: Vec<(String, CellRef)> = Vec::new();

        for (sheet, coord, _) in &formula_cells {
            let val = evaluator.eval_cell(sheet, *coord);
            match val {
                EvalValue::Unsupported(reason) => {
                    report.unsupported.push(CalcIssue { sheet: sheet.clone(), cell_ref: coord.to_a1(), reason });
                    unsupported_coords.push((sheet.clone(), *coord));
                }
                EvalValue::Cycle => {
                    report.cycles.push(CalcIssue { sheet: sheet.clone(), cell_ref: coord.to_a1(), reason: "circular formula reference detected".into() });
                    unsupported_coords.push((sheet.clone(), *coord));
                }
                other => {
                    if let EvalValue::Error(ref err_code) = other {
                        report.errors.push(CalcIssue { sheet: sheet.clone(), cell_ref: coord.to_a1(), reason: err_code.clone() });
                    }
                    if let Some(cv) = other.to_cell_value() {
                        to_write.push((sheet.clone(), *coord, cv));
                        report.evaluated += 1;
                    }
                }
            }
        }

        self.apply_calc_results(to_write, unsupported_coords)?;
        Ok(report)
    }

    /// Return all formula cells (transitively) depending on `(sheet_name, a1)`.
    pub fn dependents(&self, sheet_name: &str, a1: &str) -> Result<Vec<(String, String)>> {
        let target = CellRef::parse(a1)?;
        let formula_cells = self.collect_formula_cells()?;
        let tables = self.tables()?;

        let mut reverse: HashMap<(String, CellRef), Vec<(String, CellRef)>> = HashMap::new();
        for (sheet, coord, formula) in &formula_cells {
            if let Ok(ast) = parse_formula(formula) {
                let mut preds = HashSet::new();
                let mut visiting_names = HashSet::new();
                collect_expr_deps(self, &ast, sheet, *coord, &tables, &mut visiting_names, &mut preds);
                for p in preds { reverse.entry(p).or_default().push((sheet.clone(), *coord)); }
            }
        }

        let mut visited: BTreeSet<(String, CellRef)> = BTreeSet::new();
        let mut queue = vec![(sheet_name.to_string(), target)];
        while let Some(cur) = queue.pop() {
            if let Some(deps) = reverse.get(&cur) { for d in deps { if visited.insert(d.clone()) { queue.push(d.clone()); } } }
        }

        Ok(visited.into_iter().map(|(s, c)| (s, c.to_a1())).collect())
    }
}

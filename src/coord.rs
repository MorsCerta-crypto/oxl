use crate::error::{OxlError, Result};
use std::fmt;

/// 1-based Excel cell coordinate (e.g. B2 -> row=2, col=2).
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub struct CellRef { pub row: u32, pub col: u32 }

impl CellRef {
    pub const MAX_ROW: u32 = 1_048_576;
    pub const MAX_COL: u32 = 16_384; // XFD

    pub fn new(row: u32, col: u32) -> Result<Self> {
        if row == 0 || row > Self::MAX_ROW || col == 0 || col > Self::MAX_COL {
            return Err(OxlError::InvalidRef(format!("coordinate out of Excel bounds: row={row}, col={col}")));
        }
        Ok(Self { row, col })
    }

    /// Parse an A1-style reference (optional `$` anchors are tolerated).
    pub fn parse(input: &str) -> Result<Self> {
        let s = input.trim();
        if s.is_empty() { return Err(OxlError::InvalidRef("empty cell reference".into())); }

        let mut chars = s.chars().peekable();
        if chars.peek() == Some(&'$') { chars.next(); }

        let mut col: u32 = 0;
        let mut col_len = 0usize;
        while let Some(&ch) = chars.peek() {
            if ch.is_ascii_alphabetic() {
                let digit = (ch.to_ascii_uppercase() as u8 - b'A') as u32 + 1;
                col = col.checked_mul(26).and_then(|v| v.checked_add(digit)).ok_or_else(|| OxlError::InvalidRef(format!("column overflow in '{input}'")))?;
                col_len += 1;
                chars.next();
            } else { break; }
        }
        if col_len == 0 { return Err(OxlError::InvalidRef(format!("missing column in '{input}'"))); }

        if chars.peek() == Some(&'$') { chars.next(); }

        let row_str: String = chars.collect();
        if row_str.is_empty() || !row_str.chars().all(|c| c.is_ascii_digit()) { return Err(OxlError::InvalidRef(format!("invalid row in '{input}'"))); }
        let row: u32 = row_str.parse().map_err(|_| OxlError::InvalidRef(format!("row overflow in '{input}'")))?;

        Self::new(row, col)
    }

    /// Parse an Excel column label (e.g. `A`, `$C`, `XFD`) into a 1-based column index.
    pub fn parse_col(input: &str) -> Result<u32> {
        let s = input.trim().strip_prefix('$').unwrap_or(input.trim());
        if s.is_empty() || !s.chars().all(|c| c.is_ascii_alphabetic()) { return Err(OxlError::InvalidRef(format!("invalid column '{input}'"))); }
        let mut col: u32 = 0;
        for ch in s.chars() {
            let digit = (ch.to_ascii_uppercase() as u8 - b'A') as u32 + 1;
            col = col.checked_mul(26).and_then(|v| v.checked_add(digit)).ok_or_else(|| OxlError::InvalidRef(format!("column overflow in '{input}'")))?;
        }
        if col == 0 || col > Self::MAX_COL { return Err(OxlError::InvalidRef(format!("column '{input}' out of Excel bounds"))); }
        Ok(col)
    }

    pub fn col_letters(mut col: u32) -> String {
        let mut buf = Vec::new();
        while col > 0 {
            let rem = ((col - 1) % 26) as u8;
            buf.push((b'A' + rem) as char);
            col = (col - 1) / 26;
        }
        buf.into_iter().rev().collect()
    }

    pub fn to_a1(self) -> String { format!("{}{}", Self::col_letters(self.col), self.row) }
}

impl fmt::Display for CellRef { fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result { f.write_str(&self.to_a1()) } }

/// Rectangular 1-based range (e.g. A1:D10).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RangeRef { pub start: CellRef, pub end: CellRef }

impl RangeRef {
    pub fn new(a: CellRef, b: CellRef) -> Self {
        let start = CellRef { row: a.row.min(b.row), col: a.col.min(b.col) };
        let end = CellRef { row: a.row.max(b.row), col: a.col.max(b.col) };
        Self { start, end }
    }

    pub fn parse(input: &str) -> Result<Self> {
        let s = input.trim();
        if let Some((left, right)) = s.split_once(':') { Ok(Self::new(CellRef::parse(left)?, CellRef::parse(right)?)) }
        else { let c = CellRef::parse(s)?; Ok(Self { start: c, end: c }) }
    }

    pub fn expand_to_include(&mut self, cell: CellRef) {
        self.start.row = self.start.row.min(cell.row);
        self.start.col = self.start.col.min(cell.col);
        self.end.row = self.end.row.max(cell.row);
        self.end.col = self.end.col.max(cell.col);
    }

    pub fn to_a1(self) -> String { if self.start == self.end { self.start.to_a1() } else { format!("{}:{}", self.start.to_a1(), self.end.to_a1()) } }
}

impl fmt::Display for RangeRef { fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result { f.write_str(&self.to_a1()) } }

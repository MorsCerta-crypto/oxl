use crate::coord::{CellRef, RangeRef};
use crate::date::{self, DateFormatKind, StyleDateMap};
use crate::diff::{ChangeLog, DiffReport, ValidationReport};
use crate::error::{OxlError, Result};
use crate::package::{self, Package};
use crate::schema;
use crate::xml::{NodeId, XmlTree};
use std::collections::{BTreeMap, HashMap, HashSet};
use std::path::Path;
use std::sync::{Arc, Mutex};

#[derive(Debug, Clone, PartialEq)]
pub enum CellValue {
    Empty, Text(String), Number(f64), Bool(bool), Error(String), Date { year: i32, month: u8, day: u8 },
    DateTime { year: i32, month: u8, day: u8, hour: u8, minute: u8, second: u8 }
}

/// Entry accepted by block-range writes (`set_range`).
#[derive(Debug, Clone, PartialEq)]
pub enum RangeCellInput { Value(CellValue), Formula(String) }

impl CellValue {
    pub fn as_display_string(&self) -> Option<String> {
        match self {
            CellValue::Empty => None, CellValue::Text(s) => Some(s.clone()), CellValue::Number(n) => Some(format_number(*n)),
            CellValue::Bool(b) => Some(if *b { "TRUE".into() } else { "FALSE".into() }), CellValue::Error(e) => Some(e.clone()),
            CellValue::Date { year, month, day } => Some(format!("{year:04}-{month:02}-{day:02}")),
            CellValue::DateTime { year, month, day, hour, minute, second } => Some(format!("{year:04}-{month:02}-{day:02}T{hour:02}:{minute:02}:{second:02}"))
        }
    }

    pub fn matches_filter(&self, expected: &CellValue) -> bool {
        match (self, expected) { (CellValue::Number(a), CellValue::Number(b)) => (a - b).abs() < 1e-12, _ => self == expected }
    }
}

#[derive(Debug, Clone)]
pub struct CellInfo {
    pub cell_ref: String, pub value: CellValue, pub formula: Option<String>, pub cached: Option<CellValue>, pub stale: bool, pub style_index: Option<u32>
}

#[derive(Debug, Clone)]
pub struct SheetMeta { pub name: String, pub sheet_id: String, pub rel_id: String, pub part_path: String }

#[derive(Debug, Clone)]
pub struct DefinedName { pub name: String, pub formula: String, pub local_sheet_id: Option<usize> }

#[derive(Debug, Clone)]
pub struct TableMeta {
    pub name: String,
    pub display_name: String,
    pub sheet_name: String,
    pub sheet_part: String,
    pub table_part: String,
    pub range: RangeRef,
    pub header_row_count: u32,
    pub totals_row_count: u32,
    pub columns: Vec<String>,
    /// Optional `<calculatedColumnFormula>` per column (aligned with `columns`).
    pub column_formulas: Vec<Option<String>>,
}

impl TableMeta {
    pub fn first_data_row(&self) -> u32 { self.range.start.row + self.header_row_count }

    pub fn last_data_row(&self) -> u32 { self.range.end.row.saturating_sub(self.totals_row_count) }

    pub fn col_index(&self, col_name: &str) -> Result<u32> {
        let offset = self.columns.iter().position(|c| c == col_name)
            .ok_or_else(|| OxlError::NotFound(format!("column '{col_name}' not found in table '{}' (available: {:?})", self.name, self.columns)))?;
        Ok(self.range.start.col + offset as u32)
    }
}

#[derive(Debug, Clone)]
pub struct TableRowData { pub excel_row: u32, pub values: Vec<(String, CellValue)> }

struct SharedStringsCache {
    part_path: String,
    entries: Vec<String>,
    /// Maps plain-text strings (stored as `<si><t>...</t></si>`) to their shared-string index.
    plain_index: HashMap<String, usize>,
}

/// Per-sheet structural index for O(1) cell lookup, O(log N) row lookup,
/// accurate used-range bounds, and shared-formula master resolution.
#[derive(Debug, Default)]
struct SheetIndex {
    cells: HashMap<CellRef, NodeId>,
    rows: BTreeMap<u32, NodeId>,
    /// Shared-formula index `si -> (master_coord, master_formula)`.
    shared_formulas: HashMap<String, (CellRef, String)>,
    bounds: Option<RangeRef>,
}

impl SheetIndex {
    fn build(tree: &XmlTree) -> Self {
        let mut idx = Self::default();
        let Some(root) = tree.root() else { return idx; };
        let Some(sd) = tree.find_child_local(root, "sheetData") else { return idx; };

        for row_id in tree.find_children_local(sd, "row") {
            let row_num = tree.element(row_id).and_then(|e| e.attr("r")).and_then(|r| r.parse::<u32>().ok());
            if let Some(rn) = row_num { idx.rows.insert(rn, row_id); }
            for cid in tree.find_children_local(row_id, "c") {
                let Some(coord) = tree.element(cid).and_then(|e| e.attr("r")).and_then(|r| CellRef::parse(r).ok()) else { continue; };
                idx.cells.insert(coord, cid);
                idx.expand_bounds(coord);

                if let Some(fid) = tree.find_child_local(cid, "f") {
                    if let Some(fel) = tree.element(fid) {
                        if fel.attr("t") == Some("shared") {
                            let text = tree.text_content(fid);
                            if !text.trim().is_empty() { if let Some(si) = fel.attr("si") { idx.shared_formulas.insert(si.to_string(), (coord, text)); } }
                        }
                    }
                }
            }
        }
        idx
    }

    fn expand_bounds(&mut self, coord: CellRef) {
        match &mut self.bounds { Some(r) => r.expand_to_include(coord), None => self.bounds = Some(RangeRef { start: coord, end: coord }) }
    }
}

struct WorkbookInner {
    package: Package,
    workbook_part: String,
    sheets: Vec<SheetMeta>,
    defined_names: Vec<DefinedName>,
    date_1904: bool,
    styles_part: Option<String>,
    style_dates: Option<StyleDateMap>,
    sst: Option<SharedStringsCache>,
    sheet_indices: HashMap<String, SheetIndex>,
    change_log: ChangeLog,
    /// Formula cells freshly recalculated by `Workbook::recalculate()`.
    fresh_formulas: HashSet<(String, CellRef)>,
    /// Formula cells explicitly marked unsupported during recalculation.
    unsupported_formulas: HashSet<(String, CellRef)>,
}

/// Shared native handle to an open Excel workbook.
///
/// Cloning a `Workbook` clones the underlying `Arc`, so all Python views and Rust handles
/// observe the exact same live XML trees without parallel caches or flushing.
#[derive(Clone)]
pub struct Workbook { inner: Arc<Mutex<WorkbookInner>> }

impl Workbook {
    pub fn open(path: impl AsRef<Path>) -> Result<Self> { let pkg = Package::open(path)?; Self::from_package(pkg) }

    pub fn from_bytes(bytes: Vec<u8>) -> Result<Self> { let pkg = Package::from_bytes(bytes)?; Self::from_package(pkg) }

    /// Create a minimal valid blank `.xlsx` workbook with a single `Sheet1`.
    pub fn new() -> Result<Self> {
        let mut pkg = Package::empty();

        let content_types = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="{ct}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{wb}"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{ws}"/><Override PartName="/xl/styles.xml" ContentType="{st}"/></Types>"#,
            ct = schema::NS_CONTENT_TYPES, wb = schema::CT_WORKBOOK, ws = schema::CT_WORKSHEET, st = schema::CT_STYLES,
        );
        let root_rels = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{ns}"><Relationship Id="rId1" Type="{rel}" Target="xl/workbook.xml"/></Relationships>"#,
            ns = schema::NS_PKG_REL, rel = schema::REL_WORKBOOK,
        );
        let wb_rels = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{ns}"><Relationship Id="rId1" Type="{ws}" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{st}" Target="styles.xml"/></Relationships>"#,
            ns = schema::NS_PKG_REL, ws = schema::REL_WORKSHEET, st = schema::REL_STYLES,
        );
        let workbook_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{ns}" xmlns:r="{r}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
            ns = schema::NS_SPREADSHEETML, r = schema::NS_OFFICE_REL,
        );
        let sheet1_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{ns}" xmlns:r="{r}"><sheetData/></worksheet>"#,
            ns = schema::NS_SPREADSHEETML, r = schema::NS_OFFICE_REL,
        );
        let styles_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="{ns}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>"#,
            ns = schema::NS_SPREADSHEETML,
        );

        pkg.set_xml_part("[Content_Types].xml", XmlTree::parse(content_types.as_bytes())?);
        pkg.set_xml_part("_rels/.rels", XmlTree::parse(root_rels.as_bytes())?);
        pkg.set_xml_part("xl/_rels/workbook.xml.rels", XmlTree::parse(wb_rels.as_bytes())?);
        pkg.set_xml_part("xl/workbook.xml", XmlTree::parse(workbook_xml.as_bytes())?);
        pkg.set_xml_part("xl/worksheets/sheet1.xml", XmlTree::parse(sheet1_xml.as_bytes())?);
        pkg.set_xml_part("xl/styles.xml", XmlTree::parse(styles_xml.as_bytes())?);

        Self::from_package(pkg)
    }

    fn from_package(mut pkg: Package) -> Result<Self> {
        let root_rels = pkg.relationships("")?;
        let wb_rel = root_rels.iter().find(|r| r.rel_type == schema::REL_WORKBOOK)
            .ok_or_else(|| OxlError::Package("missing officeDocument relationship in _rels/.rels".into()))?;
        let workbook_part = package::resolve_target("", &wb_rel.target);

        let wb_rels = pkg.relationships(&workbook_part)?;
        let styles_part = wb_rels.iter().find(|r| r.rel_type == schema::REL_STYLES).map(|r| package::resolve_target(&workbook_part, &r.target));

        let rel_map: HashMap<String, String> = wb_rels.iter().map(|r| (r.id.clone(), package::resolve_target(&workbook_part, &r.target))).collect();

        let (sheets, defined_names, date_1904) = {
            let wb_tree = pkg.xml(&workbook_part)?;
            let root = wb_tree.root().ok_or_else(|| OxlError::Package("workbook.xml missing root element".into()))?;
            let date_1904 = wb_tree.find_child_local(root, "workbookPr").and_then(|pr| wb_tree.element(pr)).and_then(|el| el.attr("date1904"))
                .is_some_and(|v| v == "1" || v.eq_ignore_ascii_case("true"));

            let sheets_node = wb_tree.find_child_local(root, "sheets").ok_or_else(|| OxlError::Package("workbook.xml missing <sheets>".into()))?;
            let mut sheets = Vec::new();
            for sid in wb_tree.find_children_local(sheets_node, "sheet") {
                if let Some(el) = wb_tree.element(sid) {
                    let name = el.attr("name").ok_or_else(|| OxlError::Package("<sheet> missing name attribute".into()))?.to_string();
                    let sheet_id = el.attr("sheetId").unwrap_or("0").to_string();
                    let rel_id = el.attr_local("id").ok_or_else(|| OxlError::Package(format!("sheet '{name}' missing r:id")))?.to_string();
                    let part_path =
                        rel_map.get(&rel_id).cloned().ok_or_else(|| OxlError::Package(format!("sheet '{name}' references unknown relationship '{rel_id}'")))?;
                    sheets.push(SheetMeta { name, sheet_id, rel_id, part_path });
                }
            }

            let mut defined_names = Vec::new();
            if let Some(dn_parent) = wb_tree.find_child_local(root, "definedNames") {
                for dn_id in wb_tree.find_children_local(dn_parent, "definedName") {
                    if let Some(el) = wb_tree.element(dn_id) {
                        if let Some(name) = el.attr("name") {
                            let local_sheet_id = el.attr("localSheetId").and_then(|v| v.parse::<usize>().ok());
                            let formula = wb_tree.text_content(dn_id).trim().to_string();
                            if !formula.is_empty() { defined_names.push(DefinedName { name: name.to_string(), formula, local_sheet_id }); }
                        }
                    }
                }
            }
            (sheets, defined_names, date_1904)
        };

        Ok(Self { inner: Arc::new(Mutex::new(WorkbookInner { package: pkg, workbook_part, sheets, defined_names, date_1904, styles_part, style_dates: None,
                sst: None, sheet_indices: HashMap::new(), change_log: ChangeLog::default(), fresh_formulas: HashSet::new(), unsupported_formulas: HashSet::new()
            })) })
    }

    pub fn sheet_names(&self) -> Vec<String> { let g = self.inner.lock().unwrap(); g.sheets.iter().map(|s| s.name.clone()).collect() }

    pub fn defined_names(&self) -> Vec<DefinedName> { let g = self.inner.lock().unwrap(); g.defined_names.clone() }

    /// Resolve a defined name (`<definedName>`) checking sheet-local scope first, then workbook-global scope.
    pub fn resolve_defined_name(&self, name: &str, current_sheet: &str) -> Option<String> {
        let g = self.inner.lock().unwrap();
        let sheet_idx = g.sheets.iter().position(|s| s.name == current_sheet);
        if let Some(idx) = sheet_idx {
            if let Some(dn) = g.defined_names.iter().find(|d| d.local_sheet_id == Some(idx) && d.name.eq_ignore_ascii_case(name)) {
                return Some(dn.formula.clone());
            }
        }
        g.defined_names.iter().find(|d| d.local_sheet_id.is_none() && d.name.eq_ignore_ascii_case(name)).map(|d| d.formula.clone())
    }

    pub fn is_date_1904(&self) -> bool { self.inner.lock().unwrap().date_1904 }

    pub fn part_names(&self) -> Vec<String> { let g = self.inner.lock().unwrap(); g.package.part_names() }

    pub fn read_part_bytes(&self, part: &str) -> Result<Vec<u8>> { let g = self.inner.lock().unwrap(); g.package.read_raw(part) }

    pub fn to_bytes(&self) -> Result<Vec<u8>> { let g = self.inner.lock().unwrap(); g.package.to_bytes() }

    pub fn save(&self, dest: impl AsRef<Path>) -> Result<()> { let g = self.inner.lock().unwrap(); g.package.save(dest) }

    pub fn diff(&self) -> DiffReport { let g = self.inner.lock().unwrap(); g.change_log.to_report(g.package.dirty_parts(), g.package.removed_parts()) }

    /// Return the actual used range (`A1:F100`) of a sheet based on indexed cells, or `None` if empty.
    pub fn sheet_dimension(&self, sheet_name: &str) -> Result<Option<String>> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        g.ensure_sheet_index(&part)?;
        Ok(g.sheet_indices[&part].bounds.map(|r| r.to_a1()))
    }

    /// Return the highest occupied 1-based row number in `sheet_name` (0 if empty).
    pub(crate) fn sheet_max_row(&self, sheet_name: &str) -> Result<u32> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        g.ensure_sheet_index(&part)?;
        Ok(g.sheet_indices[&part].bounds.map(|r| r.end.row).unwrap_or(0))
    }

    pub fn get_cell(&self, sheet_name: &str, a1: &str) -> Result<CellInfo> {
        let coord = CellRef::parse(a1)?;
        let mut g = self.inner.lock().unwrap();
        g.read_cell(sheet_name, coord)
    }

    pub(crate) fn get_cell_by_ref(&self, sheet_name: &str, coord: CellRef) -> Result<CellInfo> {
        let mut g = self.inner.lock().unwrap();
        g.read_cell(sheet_name, coord)
    }

    pub fn get_range(&self, sheet_name: &str, range_a1: &str) -> Result<Vec<Vec<CellInfo>>> {
        let range = RangeRef::parse(range_a1)?;
        let mut g = self.inner.lock().unwrap();
        let mut rows = Vec::with_capacity((range.end.row - range.start.row + 1) as usize);
        for r in range.start.row..=range.end.row {
            let mut row = Vec::with_capacity((range.end.col - range.start.col + 1) as usize);
            for c in range.start.col..=range.end.col { row.push(g.read_cell(sheet_name, CellRef { row: r, col: c })?); }
            rows.push(row);
        }
        Ok(rows)
    }

    /// Write a rectangular 2D block of values or formulas into `range_a1` (e.g. `A1:C3`).
    pub fn set_range(&self, sheet_name: &str, range_a1: &str, rows: Vec<Vec<RangeCellInput>>) -> Result<()> {
        let range = RangeRef::parse(range_a1)?;
        let expected_rows = (range.end.row - range.start.row + 1) as usize;
        let expected_cols = (range.end.col - range.start.col + 1) as usize;

        if rows.len() != expected_rows { return Err(OxlError::InvalidRef(format!("range '{range_a1}' expects {expected_rows} row(s), got {}", rows.len()))); }
        for (i, row) in rows.iter().enumerate() {
            if row.len() != expected_cols {
                return Err(OxlError::InvalidRef(format!("range '{range_a1}' row {i} expects {expected_cols} column(s), got {}", row.len())));
            }
        }

        let mut g = self.inner.lock().unwrap();
        let _ = g.sheet_part(sheet_name)?;

        for (r_off, row) in rows.into_iter().enumerate() {
            for (c_off, item) in row.into_iter().enumerate() {
                let coord = CellRef { row: range.start.row + r_off as u32, col: range.start.col + c_off as u32 };
                match item {
                    RangeCellInput::Value(v) => g.write_cell_value(sheet_name, coord, v, None)?,
                    RangeCellInput::Formula(f) => g.write_cell_formula(sheet_name, coord, &f, None)?,
                }
            }
        }
        Ok(())
    }

    pub fn set_cell_value(&self, sheet_name: &str, a1: &str, value: CellValue) -> Result<()> {
        let coord = CellRef::parse(a1)?;
        let mut g = self.inner.lock().unwrap();
        g.write_cell_value(sheet_name, coord, value, None)
    }

    pub fn set_cell_formula(&self, sheet_name: &str, a1: &str, formula: &str) -> Result<()> {
        let coord = CellRef::parse(a1)?;
        let mut g = self.inner.lock().unwrap();
        g.write_cell_formula(sheet_name, coord, formula, None)
    }

    /// Return all occupied cell coordinates in `sheet_name` sorted by row then column.
    pub fn occupied_cells(&self, sheet_name: &str) -> Result<Vec<CellRef>> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        g.ensure_sheet_index(&part)?;
        let mut coords: Vec<CellRef> = g.sheet_indices[&part].cells.keys().copied().collect();
        coords.sort();
        Ok(coords)
    }

    /// Clear values and formulas in a cell (`B2`) or range (`A2:D10`) while preserving cell styles.
    pub fn clear_range(&self, sheet_name: &str, ref_a1: &str) -> Result<usize> {
        let range = if ref_a1.contains(':') { RangeRef::parse(ref_a1)? } else { let c = CellRef::parse(ref_a1)?; RangeRef { start: c, end: c } };
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        g.ensure_sheet_index(&part)?;
        let mut targets: Vec<CellRef> = g.sheet_indices[&part].cells.keys().copied()
            .filter(|c| c.row >= range.start.row && c.row <= range.end.row && c.col >= range.start.col && c.col <= range.end.col).collect();
        targets.sort();
        let mut cleared = 0usize;
        for coord in targets {
            let cur = g.read_cell(sheet_name, coord)?;
            if cur.value != CellValue::Empty || cur.formula.is_some() {
                g.write_cell_value(sheet_name, coord, CellValue::Empty, None)?;
                cleared += 1;
            }
        }
        Ok(cleared)
    }

    /// Add a new blank worksheet named `name` at the end of the workbook.
    pub fn add_sheet(&self, name: &str) -> Result<()> {
        validate_sheet_name(name)?;
        let mut g = self.inner.lock().unwrap();
        if g.sheets.iter().any(|s| s.name.eq_ignore_ascii_case(name)) { return Err(OxlError::DuplicateKey(format!("sheet '{name}' already exists"))); }
        let next_sheet_id = g.sheets.iter().filter_map(|s| s.sheet_id.parse::<u32>().ok()).max().unwrap_or(0) + 1;
        let mut n = next_sheet_id;
        let part_path = loop {
            let candidate = format!("xl/worksheets/sheet{n}.xml");
            if !g.package.has_part(&candidate) { break candidate; }
            n += 1;
        };
        let target = part_path.strip_prefix("xl/").unwrap_or(&part_path).to_string();
        let sheet_xml = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{}" xmlns:r="{}"><sheetData/></worksheet>"#, schema::NS_SPREADSHEETML,
            schema::NS_OFFICE_REL
        );
        g.package.set_xml_part(&part_path, XmlTree::parse(sheet_xml.as_bytes())?);
        g.package.ensure_content_type_override(&part_path, schema::CT_WORKSHEET)?;
        let wb_part = g.workbook_part.clone();
        let rel_id = g.package.ensure_relationship(&wb_part, schema::REL_WORKSHEET, &target)?;
        {
            let tree = g.package.xml_mut(&wb_part)?;
            let root = tree.root().ok_or_else(|| OxlError::Package("workbook.xml missing root".into()))?;
            let sheets_node = tree.find_child_local(root, "sheets").ok_or_else(|| OxlError::Package("workbook.xml missing <sheets>".into()))?;
            let el = tree.create_element(
                "sheet", vec![("name".into(), name.to_string()), ("sheetId".into(), next_sheet_id.to_string()), ("r:id".into(), rel_id.clone())])?;
            tree.append_child(sheets_node, el);
        }
        g.sheets.push(SheetMeta { name: name.to_string(), sheet_id: next_sheet_id.to_string(), rel_id, part_path });
        Ok(())
    }

    /// Remove worksheet `name` from the workbook (cannot remove the last remaining sheet).
    pub fn remove_sheet(&self, name: &str) -> Result<()> {
        let mut g = self.inner.lock().unwrap();
        let idx = g.sheets.iter().position(|s| s.name == name).ok_or_else(|| OxlError::NotFound(format!("sheet '{name}' not found")))?;
        if g.sheets.len() <= 1 { return Err(OxlError::Package("cannot remove the last remaining worksheet".into())); }
        let meta = g.sheets.remove(idx);
        let wb_part = g.workbook_part.clone();
        {
            let tree = g.package.xml_mut(&wb_part)?;
            if let Some(root) = tree.root() {
                if let Some(sheets_node) = tree.find_child_local(root, "sheets") {
                    let matches: Vec<_> = tree.find_children_local(sheets_node, "sheet").into_iter()
                        .filter(|&sid| tree.element(sid).and_then(|e| e.attr("name")).is_some_and(|n| n == name)).collect();
                    for sid in matches { tree.remove_node(sid); }
                }
            }
        }
        g.package.remove_relationship_by_id(&wb_part, &meta.rel_id)?;
        g.package.remove_part(&meta.part_path);
        g.package.remove_content_type_override(&meta.part_path)?;
        g.sheet_indices.remove(&meta.part_path);
        Ok(())
    }

    /// Rename worksheet `old_name` to `new_name`.
    pub fn rename_sheet(&self, old_name: &str, new_name: &str) -> Result<()> {
        validate_sheet_name(new_name)?;
        let mut g = self.inner.lock().unwrap();
        let idx = g.sheets.iter().position(|s| s.name == old_name).ok_or_else(|| OxlError::NotFound(format!("sheet '{old_name}' not found")))?;
        if old_name == new_name { return Ok(()); }
        if g.sheets.iter().enumerate().any(|(i, s)| i != idx && s.name.eq_ignore_ascii_case(new_name)) {
            return Err(OxlError::DuplicateKey(format!("sheet '{new_name}' already exists")));
        }
        let wb_part = g.workbook_part.clone();
        {
            let tree = g.package.xml_mut(&wb_part)?;
            if let Some(root) = tree.root() {
                if let Some(sheets_node) = tree.find_child_local(root, "sheets") {
                    for sid in tree.find_children_local(sheets_node, "sheet") {
                        if tree.element(sid).and_then(|e| e.attr("name")) == Some(old_name) {
                            if let Some(el) = tree.element_mut(sid) { el.set_attr("name", new_name.to_string()); }
                            break;
                        }
                    }
                }
            }
        }
        g.sheets[idx].name = new_name.to_string();
        Ok(())
    }

    pub fn tables(&self) -> Result<Vec<TableMeta>> { let mut g = self.inner.lock().unwrap(); g.discover_tables() }

    pub fn table_meta(&self, name: &str) -> Result<TableMeta> { let mut g = self.inner.lock().unwrap(); g.find_table(name) }

    pub fn table_rows(&self, table_name: &str) -> Result<Vec<TableRowData>> {
        let mut g = self.inner.lock().unwrap();
        let meta = g.find_table(table_name)?;
        g.read_table_rows(&meta)
    }

    pub fn table_where(&self, table_name: &str, filters: &[(String, CellValue)]) -> Result<Vec<TableRowData>> {
        let mut g = self.inner.lock().unwrap();
        let meta = g.find_table(table_name)?;
        for (col, _) in filters { meta.col_index(col)?; }
        let rows = g.read_table_rows(&meta)?;
        Ok(rows.into_iter()
            .filter(|row| filters.iter().all(|(col, expected)| row.values.iter().find(|(k, _)| k == col).is_some_and(|(_, v)| v.matches_filter(expected))))
            .collect())
    }

    pub fn table_get(&self, table_name: &str, filters: &[(String, CellValue)]) -> Result<TableRowData> {
        let matches = self.table_where(table_name, filters)?;
        match matches.len() {
            0 => Err(OxlError::NotFound(format!("no row in table '{table_name}' matching {filters:?}"))), 1 => Ok(matches.into_iter().next().unwrap()),
            n => Err(OxlError::DuplicateKey(format!("expected 1 row in table '{table_name}' matching {filters:?}, found {n}")))
        }
    }

    /// Read a single live cell from a table row by column name (backs live `TableRow.__getitem__`).
    pub fn table_get_cell(&self, table_name: &str, excel_row: u32, col_name: &str) -> Result<CellInfo> {
        let mut g = self.inner.lock().unwrap();
        let meta = g.find_table(table_name)?;
        if excel_row < meta.first_data_row() || excel_row > meta.last_data_row() {
            return Err(OxlError::InvalidRef(format!(
                "row {excel_row} is outside data rows {}..={} of table '{}'", meta.first_data_row(), meta.last_data_row(), meta.name
            )));
        }
        let col = meta.col_index(col_name)?;
        g.read_cell(&meta.sheet_name, CellRef { row: excel_row, col })
    }

    /// Read a single live row from a table (backs live `TableRow.to_dict()`).
    pub fn table_get_row(&self, table_name: &str, excel_row: u32) -> Result<TableRowData> {
        let mut g = self.inner.lock().unwrap();
        let meta = g.find_table(table_name)?;
        if excel_row < meta.first_data_row() || excel_row > meta.last_data_row() {
            return Err(OxlError::InvalidRef(format!(
                "row {excel_row} is outside data rows {}..={} of table '{}'", meta.first_data_row(), meta.last_data_row(), meta.name
            )));
        }
        let mut values = Vec::with_capacity(meta.columns.len());
        for (i, col_name) in meta.columns.iter().enumerate() {
            let coord = CellRef { row: excel_row, col: meta.range.start.col + i as u32 };
            let info = g.read_cell(&meta.sheet_name, coord)?;
            values.push((col_name.clone(), info.value));
        }
        Ok(TableRowData { excel_row, values })
    }

    pub fn table_set_cell(&self, table_name: &str, excel_row: u32, col_name: &str, value: CellValue) -> Result<()> {
        let mut g = self.inner.lock().unwrap();
        let meta = g.find_table(table_name)?;
        if excel_row < meta.first_data_row() || excel_row > meta.last_data_row() {
            return Err(OxlError::InvalidRef(format!(
                "row {excel_row} is outside data rows {}..={} of table '{}'", meta.first_data_row(), meta.last_data_row(), meta.name
            )));
        }
        let col = meta.col_index(col_name)?;
        g.write_cell_value(&meta.sheet_name, CellRef { row: excel_row, col }, value, None)
    }

    pub fn table_append(&self, table_name: &str, rows: Vec<HashMap<String, CellValue>>) -> Result<RangeRef> {
        if rows.is_empty() { return Ok(self.table_meta(table_name)?.range); }
        let mut g = self.inner.lock().unwrap();
        let all_tables = g.discover_tables()?;
        let meta = all_tables.iter().find(|t| t.name == table_name || t.display_name == table_name).cloned().ok_or_else(|| {
            let names: Vec<_> = all_tables.iter().map(|t| t.name.as_str()).collect();
            OxlError::NotFound(format!("table '{table_name}' not found (available: {names:?})"))
        })?;

        if meta.totals_row_count > 0 {
            return Err(OxlError::Unsupported(format!(
                "table '{}' has a totals row (totalsRowCount={}); appending with totals-row shifting is planned after v0.1", meta.name, meta.totals_row_count
            )));
        }

        // Preflight 1: validate every supplied column name.
        for row in &rows { for col_name in row.keys() { meta.col_index(col_name)?; } }

        let start_new_row = meta.range.end.row + 1;
        let rows_added = rows.len();
        let end_new_row = meta.range.end.row + rows_added as u32;

        // Preflight 2: collision check against other tables on the same sheet.
        for other in &all_tables {
            if other.name != meta.name && other.sheet_name == meta.sheet_name {
                let rows_overlap = start_new_row <= other.range.end.row && end_new_row >= other.range.start.row;
                let cols_overlap = meta.range.start.col <= other.range.end.col && meta.range.end.col >= other.range.start.col;
                if rows_overlap && cols_overlap {
                    return Err(OxlError::Validation(format!(
                        "cannot append {} row(s) to table '{}': expanded area collides with table '{}' ({})", rows_added, meta.name, other.name,
                        other.range.to_a1()
                    )));
                }
            }
        }

        // Preflight 3: collision check against existing occupied cells directly below the table.
        for target_row in start_new_row..=end_new_row {
            for i in 0..meta.columns.len() {
                let coord = CellRef { row: target_row, col: meta.range.start.col + i as u32 };
                let existing = g.read_cell(&meta.sheet_name, coord)?;
                if existing.value != CellValue::Empty || existing.formula.is_some() {
                    return Err(OxlError::Validation(format!(
                        "cannot append to table '{}': cell {}!{} below the table is already occupied", meta.name, meta.sheet_name, coord.to_a1()
                    )));
                }
            }
        }

        // Snapshot styles from the last existing data row to preserve template formatting.
        let template_row = meta.last_data_row();
        let mut col_styles: Vec<Option<u32>> = Vec::with_capacity(meta.columns.len());
        for i in 0..meta.columns.len() {
            let c = CellRef { row: template_row, col: meta.range.start.col + i as u32 };
            let info = g.read_cell(&meta.sheet_name, c)?;
            col_styles.push(info.style_index);
        }

        let old_ref = meta.range.to_a1();

        for (offset, row_map) in rows.into_iter().enumerate() {
            let target_row = start_new_row + offset as u32;
            for (i, col_name) in meta.columns.iter().enumerate() {
                let target_col = meta.range.start.col + i as u32;
                let coord = CellRef { row: target_row, col: target_col };
                let style = col_styles[i];

                if let Some(val) = row_map.get(col_name) {
                    if *val != CellValue::Empty || style.is_some() { g.write_cell_value(&meta.sheet_name, coord, val.clone(), style)?; }
                } else if let Some(ref calc_formula) = meta.column_formulas[i] {
                    let adapted = shift_a1_formula(calc_formula, target_row as i64 - meta.first_data_row() as i64, 0);
                    g.write_cell_formula(&meta.sheet_name, coord, &adapted, style)?;
                } else if style.is_some() { g.write_cell_value(&meta.sheet_name, coord, CellValue::Empty, style)?; }
            }
        }

        let new_range = RangeRef { start: meta.range.start, end: CellRef { row: end_new_row, col: meta.range.end.col } };
        let new_ref = new_range.to_a1();

        // Update table/@ref and table/autoFilter/@ref inside the table part.
        {
            let tbl_tree = g.package.xml_mut(&meta.table_part)?;
            let root = tbl_tree.root().ok_or_else(|| OxlError::Package(format!("{} missing root", meta.table_part)))?;
            if let Some(el) = tbl_tree.element_mut(root) { el.set_attr("ref", new_ref.clone()); }
            if let Some(af) = tbl_tree.find_child_local(root, "autoFilter") {
                if let Some(el) = tbl_tree.element_mut(af) { el.set_attr("ref", new_ref.clone()); }
            }
        }

        g.change_log.record_table(&meta.name, &meta.sheet_name, old_ref, new_ref, rows_added);

        Ok(new_range)
    }

    /// Low-level escape hatch: return live UTF-8 XML of a sheet.
    pub fn sheet_xml(&self, sheet_name: &str) -> Result<String> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        g.package.xml(&part)?.to_xml_string()
    }

    /// Low-level escape hatch: parse an XML fragment (e.g. from Python `e.autoFilter(...)`)
    /// and attach it directly to the sheet's `<worksheet>` root in canonical schema order.
    pub fn sheet_attach_xml(&self, sheet_name: &str, xml_fragment: &str, index: Option<usize>) -> Result<()> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        g.sheet_indices.remove(&part);
        let tree = g.package.xml_mut(&part)?;
        let root = tree.root().ok_or_else(|| OxlError::Package(format!("{part} missing root element")))?;
        tree.attach_xml_fragment(root, xml_fragment, index)?;
        Ok(())
    }

    /// Collect every formula cell across all sheets in deterministic order,
    /// transparently resolving `<f t="shared" si="..."/>` follower cells!
    pub(crate) fn collect_formula_cells(&self) -> Result<Vec<(String, CellRef, String)>> {
        let mut g = self.inner.lock().unwrap();
        let sheets = g.sheets.clone();
        let mut out = Vec::new();
        for s in sheets {
            g.ensure_sheet_index(&s.part_path)?;
            let shared_map = g.sheet_indices[&s.part_path].shared_formulas.clone();
            let tree = g.package.xml(&s.part_path)?;
            let Some(root) = tree.root() else { continue };
            let Some(sd) = tree.find_child_local(root, "sheetData") else { continue; };
            for row_id in tree.find_children_local(sd, "row") {
                for cid in tree.find_children_local(row_id, "c") {
                    let Some(fid) = tree.find_child_local(cid, "f") else { continue; };
                    let Some(coord) = tree.element(cid).and_then(|e| e.attr("r")).and_then(|r| CellRef::parse(r).ok()) else { continue; };
                    if let Some(resolved) = resolve_formula_node(tree, fid, coord, &shared_map) { out.push((s.name.clone(), coord, resolved)); }
                }
            }
        }
        Ok(out)
    }

    /// Write evaluated formula results back into `<v>` caches in O(1) per cell
    /// without altering `<f>` or `s`.
    pub(crate) fn apply_calc_results(&self, evaluated: Vec<(String, CellRef, CellValue)>, unsupported: Vec<(String, CellRef)>) -> Result<()> {
        let mut g = self.inner.lock().unwrap();
        let date_1904 = g.date_1904;

        for (sheet_name, coord, val) in evaluated {
            let part = g.sheet_part(&sheet_name)?.to_string();
            g.ensure_sheet_index(&part)?;
            let Some(&cid) = g.sheet_indices[&part].cells.get(&coord) else { continue; };

            let tree = g.package.xml_mut(&part)?;

            // Remove old `<v>` while preserving `<f>` and `s`!
            for v_id in tree.find_children_local(cid, "v") { tree.remove_node(v_id); }

            write_cell_v_node(tree, cid, &val, None, date_1904)?;

            g.unsupported_formulas.remove(&(sheet_name.clone(), coord));
            g.fresh_formulas.insert((sheet_name, coord));
        }

        for (sheet_name, coord) in &unsupported {
            g.fresh_formulas.remove(&(sheet_name.clone(), *coord));
            g.unsupported_formulas.insert((sheet_name.clone(), *coord));
        }

        if unsupported.is_empty() { g.change_log.needs_recalc = false; } else {
            g.invalidate_calc_chain()?;
            g.change_log.needs_recalc = true;
        }
        Ok(())
    }

    /// Return 1-based row numbers marked `hidden="1"` or `hidden="true"` on `sheet_name`.
    pub(crate) fn hidden_rows(&self, sheet_name: &str) -> Result<HashSet<u32>> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        let tree = g.package.xml(&part)?;
        let mut hidden = HashSet::new();
        let Some(root) = tree.root() else { return Ok(hidden); };
        let Some(sd) = tree.find_child_local(root, "sheetData") else { return Ok(hidden); };
        for row_id in tree.find_children_local(sd, "row") {
            let Some(el) = tree.element(row_id) else { continue; };
            if matches!(el.attr("hidden"), Some("1" | "true")) { if let Some(rn) = el.attr("r").and_then(|r| r.parse::<u32>().ok()) { hidden.insert(rn); } }
        }
        Ok(hidden)
    }

    /// Return raw worksheet XML bytes, raw SST bytes (or already-loaded SST entries),
    /// style date map, and `date_1904` without parsing untouched sheets into an `XmlTree`.
    pub(crate) fn stream_inputs(&self, sheet_name: &str) -> Result<(Vec<u8>, Option<Vec<u8>>, Option<Vec<String>>, StyleDateMap, bool)> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        let sheet_bytes = g.package.read_raw(&part)?;
        let (sst_bytes, sst_entries) = if let Some(ref cache) = g.sst { (None, Some(cache.entries.clone())) } else {
            let wb_part = g.workbook_part.clone();
            let rels = g.package.relationships(&wb_part)?;
            let sp = rels.iter().find(|r| r.rel_type == schema::REL_SHARED_STRINGS).map(|r| package::resolve_target(&wb_part, &r.target))
                .filter(|p| g.package.has_part(p));
            let raw = match sp { Some(p) => Some(g.package.read_raw(&p)?), None => None };
            (raw, None)
        };
        let styles = g.ensure_style_dates_loaded()?.clone();
        let date_1904 = g.date_1904;
        Ok((sheet_bytes, sst_bytes, sst_entries, styles, date_1904))
    }

    /// Validate XML well-formedness, compiled SDK child-element ordering & required attributes,
    /// package relationships, and table references.
    pub fn validate(&self) -> ValidationReport {
        let mut g = self.inner.lock().unwrap();
        let mut report = ValidationReport::default();

        for required in ["[Content_Types].xml", "_rels/.rels"] {
            if !g.package.has_part(required) { report.errors.push(format!("missing required OPC part '{required}'")); } else {
                match g.package.xml(required) { Ok(_) => report.checked_parts.push(required.into()), Err(e) => report.errors.push(format!("{required}: {e}")) }
            }
        }

        let wb_part = g.workbook_part.clone();
        match g.package.xml(&wb_part) {
            Ok(tree) => {
                report.checked_parts.push(wb_part.clone());
                validate_tree_schema(&wb_part, tree, &mut report.errors);
            }
            Err(e) => report.errors.push(format!("{wb_part}: {e}")),
        }

        if let Some(ref st_part) = g.styles_part.clone() {
            if g.package.has_part(st_part) {
                match g.package.xml(st_part) {
                    Ok(tree) => {
                        report.checked_parts.push(st_part.clone());
                        validate_tree_schema(st_part, tree, &mut report.errors);
                    }
                    Err(e) => report.errors.push(format!("{st_part}: {e}")),
                }
            }
        }

        let sheets = g.sheets.clone();
        for s in &sheets {
            if !g.package.has_part(&s.part_path) { report.errors.push(format!("sheet '{}' references missing part '{}'", s.name, s.part_path)); continue; }
            match g.package.xml(&s.part_path) {
                Ok(tree) => {
                    report.checked_parts.push(s.part_path.clone());
                    validate_tree_schema(&s.part_path, tree, &mut report.errors);
                }
                Err(e) => report.errors.push(format!("{}: {e}", s.part_path)),
            }
        }

        match g.discover_tables() {
            Ok(tables) => {
                for t in tables {
                    match g.package.xml(&t.table_part) {
                        Ok(tree) => {
                            report.checked_parts.push(t.table_part.clone());
                            validate_tree_schema(&t.table_part, tree, &mut report.errors);
                        }
                        Err(e) => report.errors.push(format!("{}: {e}", t.table_part)),
                    }
                    let width = (t.range.end.col - t.range.start.col + 1) as usize;
                    if width != t.columns.len() {
                        report.errors.push(format!(
                            "table '{}' ref '{}' has width {width} but {} <tableColumn> entries", t.name, t.range.to_a1(), t.columns.len()
                        ));
                    }
                }
            }
            Err(e) => report.errors.push(format!("tables: {e}")),
        }

        report.unchecked_notes.push(format!(
            "validated against compiled SDK metadata (revision {}); lexical regex facets and cross-part semantic rules are partial", schema::SDK_REVISION
        ));
        report
    }

    /// Return whether `<sheetProtection>` is enabled on `sheet_name`.
    pub fn sheet_protection(&self, sheet_name: &str) -> Result<bool> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        let tree = g.package.xml(&part)?;
        let Some(root) = tree.root() else { return Ok(false); };
        let Some(prot) = tree.find_child_local(root, "sheetProtection") else { return Ok(false); };
        let sheet_attr = tree.element(prot).and_then(|e| e.attr("sheet"));
        Ok(sheet_attr.is_none_or(|v| v == "1" || v.eq_ignore_ascii_case("true")))
    }

    /// Add or update a workbook- or sheet-scoped `<definedName>`.
    pub fn set_defined_name(&self, name: &str, formula: &str, local_sheet_id: Option<usize>) -> Result<()> {
        let mut g = self.inner.lock().unwrap();
        let wb_part = g.workbook_part.clone();
        let cleaned = formula.strip_prefix('=').unwrap_or(formula).to_string();
        {
            let tree = g.package.xml_mut(&wb_part)?;
            let root = tree.root().ok_or_else(|| OxlError::Package("workbook.xml missing root".into()))?;
            let dns = match tree.find_child_local(root, "definedNames") {
                Some(id) => id,
                None => {
                    let id = tree.create_element("definedNames", Vec::new())?;
                    tree.insert_in_schema_order(root, id);
                    id
                }
            };
            let existing = tree.find_children_local(dns, "definedName").into_iter().find(|&cid| {
                tree.element(cid)
                    .is_some_and(|el| el.attr("name") == Some(name) && el.attr("localSheetId").and_then(|s| s.parse::<usize>().ok()) == local_sheet_id)
            });
            let nid = match existing {
                Some(id) => id,
                None => {
                    let mut attrs = vec![("name".into(), name.to_string())];
                    if let Some(lid) = local_sheet_id { attrs.push(("localSheetId".into(), lid.to_string())); }
                    let id = tree.create_element("definedName", attrs)?;
                    tree.append_child(dns, id);
                    id
                }
            };
            tree.set_text(nid, &cleaned)?;
        }
        if let Some(dn) = g.defined_names.iter_mut().find(|d| d.name == name && d.local_sheet_id == local_sheet_id) { dn.formula = cleaned; }
        else { g.defined_names.push(DefinedName { name: name.to_string(), formula: cleaned, local_sheet_id }); }
        Ok(())
    }

    /// Remove a `<definedName>` by name (returns `true` if removed).
    pub fn remove_defined_name(&self, name: &str) -> Result<bool> {
        let mut g = self.inner.lock().unwrap();
        let wb_part = g.workbook_part.clone();
        let mut removed = false;
        {
            let tree = g.package.xml_mut(&wb_part)?;
            if let Some(root) = tree.root() {
                if let Some(dns) = tree.find_child_local(root, "definedNames") {
                    let matches: Vec<_> = tree.find_children_local(dns, "definedName").into_iter()
                        .filter(|&cid| tree.element(cid).and_then(|e| e.attr("name")) == Some(name)).collect();
                    for cid in matches {
                        tree.remove_node(cid);
                        removed = true;
                    }
                }
            }
        }
        g.defined_names.retain(|d| d.name != name);
        Ok(removed)
    }

    /// Parse and return metadata for all OOXML charts attached to `sheet_name`.
    pub fn charts(&self, sheet_name: &str) -> Result<Vec<crate::chart::ChartInfo>> {
        let mut g = self.inner.lock().unwrap();
        let sheet_part = g.sheet_part(sheet_name)?.to_string();
        let sheet_rels = g.package.relationships(&sheet_part)?;
        let mut chart_parts = Vec::new();
        for rel in sheet_rels {
            if !rel.rel_type.ends_with("/drawing") { continue; }
            let drawing_part = package::resolve_target(&sheet_part, &rel.target);
            if !g.package.has_part(&drawing_part) { continue; }
            let draw_rels = g.package.relationships(&drawing_part)?;
            for drel in draw_rels {
                if !drel.rel_type.ends_with("/chart") { continue; }
                let cpart = package::resolve_target(&drawing_part, &drel.target);
                if g.package.has_part(&cpart) { chart_parts.push(cpart); }
            }
        }
        let mut out = Vec::with_capacity(chart_parts.len());
        for cpart in chart_parts {
            let bytes = g.package.read_raw(&cpart)?;
            out.push(crate::chart::parse_chart_xml(&bytes)?);
        }
        Ok(out)
    }

    /// Attach a chart XML payload (`<c:chartSpace>`) to `sheet_name` at cell `anchor`.
    pub fn attach_chart_xml(&self, sheet_name: &str, anchor: &str, chart_xml: &str) -> Result<String> {
        let anchor_ref = CellRef::parse(anchor)?;
        let mut g = self.inner.lock().unwrap();
        let sheet_part = g.sheet_part(sheet_name)?.to_string();

        // Allocate unique chart part path
        let mut cn = 1usize;
        let chart_part = loop {
            let p = format!("xl/charts/chart{cn}.xml");
            if !g.package.has_part(&p) { break p; }
            cn += 1;
        };
        g.package.set_raw_part(&chart_part, chart_xml.as_bytes().to_vec());
        g.package.ensure_content_type_override(&chart_part, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml")?;

        // Find existing drawing part on sheet or create one
        let sheet_rels = g.package.relationships(&sheet_part)?;
        let existing_drawing = sheet_rels.iter().find(|r| r.rel_type.ends_with("/drawing")).map(|r| package::resolve_target(&sheet_part, &r.target));

        let drawing_part = match existing_drawing {
            Some(dp) => dp,
            None => {
                let mut dn = 1usize;
                let dp = loop {
                    let p = format!("xl/drawings/drawing{dn}.xml");
                    if !g.package.has_part(&p) { break p; }
                    dn += 1;
                };
                let empty_wsdr = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>"#;
                g.package.set_xml_part(&dp, XmlTree::parse(empty_wsdr.as_bytes())?);
                g.package.ensure_content_type_override(&dp, "application/vnd.openxmlformats-officedocument.drawing+xml")?;
                let rel_target = format!("../{}", dp.strip_prefix("xl/").unwrap_or(&dp));
                let draw_rid =
                    g.package.ensure_relationship(&sheet_part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing", &rel_target)?;
                let stree = g.package.xml_mut(&sheet_part)?;
                if let Some(root) = stree.root() {
                    if let Some(root_el) = stree.element_mut(root) {
                        if root_el.attr("xmlns:r").is_none() { root_el.set_attr("xmlns:r", schema::NS_OFFICE_REL.to_string()); }
                    }
                    if stree.find_child_local(root, "drawing").is_none() {
                        let dnode = stree.create_element("drawing", vec![("r:id".into(), draw_rid)])?;
                        stree.insert_in_schema_order(root, dnode);
                    }
                }
                dp
            }
        };

        let chart_rel_target = format!("../{}", chart_part.strip_prefix("xl/").unwrap_or(&chart_part));
        let chart_rid =
            g.package.ensure_relationship(&drawing_part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart", &chart_rel_target)?;
        let c0 = anchor_ref.col - 1;
        let r0 = anchor_ref.row - 1;
        let anchor_xml = format!(
            r#"<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:from><xdr:col>{c0}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r0}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{cn}" name="Chart {cn}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="{chart_rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"#,
            c0 + 10, r0 + 18
        );
        let dtree = g.package.xml_mut(&drawing_part)?;
        if let Some(root) = dtree.root() { dtree.attach_xml_fragment(root, &anchor_xml, None)?; }
        Ok(chart_part)
    }

    /// Build and attach a stacked range bar chart to `sheet_name` at `anchor`.
    pub fn add_range_bar_chart(&self, sheet_name: &str, anchor: &str, spec: &crate::chart::BarChartSpec) -> Result<String> {
        let xml = crate::chart::build_range_bar_chart_xml(spec);
        self.attach_chart_xml(sheet_name, anchor, &xml)
    }

    /// Build and attach a line chart to `sheet_name` at `anchor`.
    pub fn add_line_chart(&self, sheet_name: &str, anchor: &str, spec: &crate::chart::LineChartSpec) -> Result<String> {
        let xml = crate::chart::build_line_chart_xml(spec);
        self.attach_chart_xml(sheet_name, anchor, &xml)
    }

    /// Return whether the workbook package contains a VBA project part (`.xlsm`).
    pub fn has_vba(&self) -> bool { self.part_names().iter().any(|p| p.to_ascii_lowercase().ends_with("vbaproject.bin")) }

    /// Return all merged cell ranges (e.g. `["A1:C1", ...]`) on `sheet_name`.
    pub fn merged_cells(&self, sheet_name: &str) -> Result<Vec<String>> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        let tree = g.package.xml(&part)?;
        let Some(root) = tree.root() else { return Ok(Vec::new()); };
        let Some(mc) = tree.find_child_local(root, "mergeCells") else { return Ok(Vec::new()); };
        Ok(tree.find_children_local(mc, "mergeCell").into_iter().filter_map(|id| tree.element(id).and_then(|e| e.attr("ref")).map(str::to_string)).collect())
    }

    /// Return sorted 1-based row numbers marked hidden on `sheet_name`.
    pub fn hidden_rows_list(&self, sheet_name: &str) -> Result<Vec<u32>> {
        let mut rows: Vec<u32> = self.hidden_rows(sheet_name)?.into_iter().collect();
        rows.sort_unstable();
        Ok(rows)
    }

    /// Return sorted 1-based column indices marked hidden in `<cols>` on `sheet_name`.
    pub fn hidden_columns(&self, sheet_name: &str) -> Result<Vec<u32>> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        let tree = g.package.xml(&part)?;
        let mut hidden = std::collections::BTreeSet::new();
        let Some(root) = tree.root() else { return Ok(Vec::new()); };
        for cols_id in tree.find_children_local(root, "cols") {
            for col_id in tree.find_children_local(cols_id, "col") {
                let Some(el) = tree.element(col_id) else { continue; };
                if matches!(el.attr("hidden"), Some("1" | "true")) {
                    let min_c = el.attr("min").and_then(|s| s.parse::<u32>().ok()).unwrap_or(0);
                    let max_c = el.attr("max").and_then(|s| s.parse::<u32>().ok()).unwrap_or(min_c);
                    if min_c > 0 && max_c >= min_c && max_c - min_c < 10_000 { for c in min_c..=max_c { hidden.insert(c); } }
                }
            }
        }
        Ok(hidden.into_iter().collect())
    }

    /// Return the worksheet visibility state (`"visible"`, `"hidden"`, or `"veryHidden"`).
    pub fn sheet_state(&self, sheet_name: &str) -> Result<String> {
        let mut g = self.inner.lock().unwrap();
        let wb_part = g.workbook_part.clone();
        let tree = g.package.xml(&wb_part)?;
        let root = tree.root().ok_or_else(|| OxlError::Package("workbook.xml missing root".into()))?;
        let sheets = tree.find_child_local(root, "sheets").ok_or_else(|| OxlError::Package("workbook.xml missing <sheets>".into()))?;
        for sid in tree.find_children_local(sheets, "sheet") {
            if let Some(el) = tree.element(sid) { if el.attr("name") == Some(sheet_name) { return Ok(el.attr("state").unwrap_or("visible").to_string()); } }
        }
        Err(OxlError::NotFound(format!("sheet '{sheet_name}' not found")))
    }

    /// Return the print area formula for `sheet_name` (from `_xlnm.Print_Area`), if set.
    pub fn print_area(&self, sheet_name: &str) -> Result<Option<String>> {
        let g = self.inner.lock().unwrap();
        let idx = g.sheets.iter().position(|s| s.name == sheet_name).ok_or_else(|| OxlError::NotFound(format!("sheet '{sheet_name}' not found")))?;
        Ok(g.defined_names.iter().find(|d| d.name.eq_ignore_ascii_case("_xlnm.Print_Area") && d.local_sheet_id == Some(idx)).map(|d| d.formula.clone()))
    }

    /// Return `{cell_ref: comment_text}` parsed from the worksheet's comments part.
    pub fn comments(&self, sheet_name: &str) -> Result<BTreeMap<String, String>> {
        let mut g = self.inner.lock().unwrap();
        let sheet_part = g.sheet_part(sheet_name)?.to_string();
        let rels = g.package.relationships(&sheet_part)?;
        let Some(crel) = rels.iter().find(|r| r.rel_type.ends_with("/comments")) else { return Ok(BTreeMap::new()); };
        let cpart = package::resolve_target(&sheet_part, &crel.target);
        if !g.package.has_part(&cpart) { return Ok(BTreeMap::new()); }
        let tree = g.package.xml(&cpart)?;
        let mut out = BTreeMap::new();
        let Some(root) = tree.root() else { return Ok(out); };
        let Some(list) = tree.find_child_local(root, "commentList") else { return Ok(out); };
        for cid in tree.find_children_local(list, "comment") {
            let Some(el) = tree.element(cid) else { continue; };
            let Some(cell_ref) = el.attr("ref").map(str::to_string) else { continue; };
            let text = tree.find_child_local(cid, "text").map(|tid| tree.deep_text_content(tid)).unwrap_or_default();
            out.insert(cell_ref, text);
        }
        Ok(out)
    }

    /// Return `<dataValidation>` rules on `sheet_name`.
    pub fn data_validations(&self, sheet_name: &str) -> Result<Vec<DataValidationInfo>> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        let tree = g.package.xml(&part)?;
        let mut out = Vec::new();
        let Some(root) = tree.root() else { return Ok(out); };
        let Some(dvs) = tree.find_child_local(root, "dataValidations") else { return Ok(out); };
        for dvid in tree.find_children_local(dvs, "dataValidation") {
            let Some(el) = tree.element(dvid) else { continue; };
            out.push(DataValidationInfo { dv_type: el.attr("type").map(str::to_string), sqref: el.attr("sqref").unwrap_or_default().to_string(),
                operator: el.attr("operator").map(str::to_string), formula1: tree.find_child_local(dvid, "formula1").map(|id| tree.text_content(id)),
                formula2: tree.find_child_local(dvid, "formula2").map(|id| tree.text_content(id)),
                allow_blank: matches!(el.attr("allowBlank"), Some("1" | "true")),
                show_error_message: el.attr("showErrorMessage").is_none_or(|v| v == "1" || v.eq_ignore_ascii_case("true")) });
        }
        Ok(out)
    }

    /// Resolve style details for a single cell (number format, font bold/italic/name/size/color, fill).
    pub fn cell_style_info(&self, sheet_name: &str, a1: &str) -> Result<CellStyleInfo> {
        let coord = CellRef::parse(a1)?;
        let mut g = self.inner.lock().unwrap();
        let info = g.read_cell(sheet_name, coord)?;
        Ok(g.resolve_style_info(info.style_index))
    }

    /// Return all occupied cells on `sheet_name` sorted by `(row, col)` with resolved number format.
    pub fn sheet_cells(&self, sheet_name: &str) -> Result<Vec<(CellRef, CellInfo, String)>> {
        let mut g = self.inner.lock().unwrap();
        let part = g.sheet_part(sheet_name)?.to_string();
        g.ensure_sheet_index(&part)?;
        let mut coords: Vec<CellRef> = g.sheet_indices[&part].cells.keys().copied().collect();
        coords.sort_unstable();
        let mut out = Vec::with_capacity(coords.len());
        for coord in coords {
            let info = g.read_cell(sheet_name, coord)?;
            let nf = g.resolve_style_info(info.style_index).number_format;
            out.push((coord, info, nf));
        }
        Ok(out)
    }
}

#[derive(Debug, Clone, PartialEq)]
pub struct DataValidationInfo {
    pub dv_type: Option<String>, pub sqref: String, pub operator: Option<String>, pub formula1: Option<String>, pub formula2: Option<String>,
    pub allow_blank: bool, pub show_error_message: bool
}

#[derive(Debug, Clone, PartialEq)]
pub struct CellStyleInfo {
    pub has_style: bool, pub number_format: String, pub font_bold: bool, pub font_italic: bool, pub font_name: Option<String>, pub font_size: Option<f64>,
    pub font_color: Option<String>, pub fill_pattern: Option<String>, pub fill_fg_color: Option<String>
}

impl Default for CellStyleInfo {
    fn default() -> Self {
        Self { has_style: false, number_format: "General".into(), font_bold: false, font_italic: false, font_name: None, font_size: None, font_color: None,
            fill_pattern: None, fill_fg_color: None }
    }
}

fn builtin_num_fmt(id: u32) -> &'static str {
    match id {
        0 => "General", 1 => "0", 2 => "0.00", 3 => "#,##0", 4 => "#,##0.00", 9 => "0%", 10 => "0.00%", 11 => "0.00E+00", 12 => "# ?/?", 13 => "# ??/??",
        14 => "mm-dd-yy", 15 => "d-mmm-yy", 16 => "d-mmm", 17 => "mmm-yy", 18 => "h:mm AM/PM", 19 => "h:mm:ss AM/PM", 20 => "h:mm", 21 => "h:mm:ss",
        22 => "m/d/yy h:mm", 37 => "#,##0 ;(#,##0)", 38 => "#,##0 ;[Red](#,##0)", 39 => "#,##0.00;(#,##0.00)", 40 => "#,##0.00;[Red](#,##0.00)", 45 => "mm:ss",
        46 => "[h]:mm:ss", 47 => "mmss.0", 48 => "##0.0E+0", 49 => "@", _ => "General"
    }
}

impl WorkbookInner {
    fn sheet_part(&self, sheet_name: &str) -> Result<&str> {
        self.sheets.iter().find(|s| s.name == sheet_name).map(|s| s.part_path.as_str()).ok_or_else(|| {
            let names: Vec<_> = self.sheets.iter().map(|s| s.name.as_str()).collect();
            OxlError::NotFound(format!("sheet '{sheet_name}' not found (available: {names:?})"))
        })
    }

    fn ensure_sheet_index(&mut self, part: &str) -> Result<()> {
        if !self.sheet_indices.contains_key(part) {
            let tree = self.package.xml(part)?;
            let idx = SheetIndex::build(tree);
            self.sheet_indices.insert(part.to_string(), idx);
        }
        Ok(())
    }

    fn resolve_style_info(&mut self, style_index: Option<u32>) -> CellStyleInfo {
        let mut info = CellStyleInfo::default();
        let Some(sidx) = style_index else { return info; };
        info.has_style = sidx > 0;
        let Some(styles_part) = self.styles_part.clone() else { return info; };
        let Ok(tree) = self.package.xml(&styles_part) else { return info; };
        let Some(root) = tree.root() else { return info; };
        let Some(xfs) = tree.find_child_local(root, "cellXfs") else { return info; };
        let xf_nodes = tree.find_children_local(xfs, "xf");
        let Some(&xf_id) = xf_nodes.get(sidx as usize) else { return info; };
        let Some(xf_el) = tree.element(xf_id) else { return info; };

        if let Some(nf_id) = xf_el.attr("numFmtId").and_then(|s| s.parse::<u32>().ok()) {
            let mut found = None;
            if let Some(nfs) = tree.find_child_local(root, "numFmts") {
                for nid in tree.find_children_local(nfs, "numFmt") {
                    if let Some(ne) = tree.element(nid) {
                        if ne.attr("numFmtId").and_then(|s| s.parse::<u32>().ok()) == Some(nf_id) { found = ne.attr("formatCode").map(str::to_string); break; }
                    }
                }
            }
            info.number_format = found.unwrap_or_else(|| builtin_num_fmt(nf_id).to_string());
        }
        if let Some(font_idx) = xf_el.attr("fontId").and_then(|s| s.parse::<usize>().ok()) {
            if let Some(fonts) = tree.find_child_local(root, "fonts") {
                if let Some(&fid) = tree.find_children_local(fonts, "font").get(font_idx) {
                    info.font_bold = tree.find_child_local(fid, "b")
                        .is_some_and(|id| tree.element(id).and_then(|e| e.attr("val")).is_none_or(|v| v != "0" && !v.eq_ignore_ascii_case("false")));
                    info.font_italic = tree.find_child_local(fid, "i")
                        .is_some_and(|id| tree.element(id).and_then(|e| e.attr("val")).is_none_or(|v| v != "0" && !v.eq_ignore_ascii_case("false")));
                    info.font_name = tree.find_child_local(fid, "name").and_then(|id| tree.element(id)).and_then(|e| e.attr("val")).map(str::to_string);
                    info.font_size = tree.find_child_local(fid, "sz").and_then(|id| tree.element(id)).and_then(|e| e.attr("val")).and_then(|v| v.parse().ok());
                    info.font_color = tree.find_child_local(fid, "color").and_then(|id| tree.element(id)).and_then(|e| e.attr("rgb")).map(str::to_string);
                }
            }
        }
        if let Some(fill_idx) = xf_el.attr("fillId").and_then(|s| s.parse::<usize>().ok()) {
            if let Some(fills) = tree.find_child_local(root, "fills") {
                if let Some(&fid) = tree.find_children_local(fills, "fill").get(fill_idx) {
                    if let Some(pf) = tree.find_child_local(fid, "patternFill") {
                        info.fill_pattern = tree.element(pf).and_then(|e| e.attr("patternType")).map(str::to_string);
                        info.fill_fg_color =
                            tree.find_child_local(pf, "fgColor").and_then(|id| tree.element(id)).and_then(|e| e.attr("rgb")).map(str::to_string);
                    }
                }
            }
        }
        info
    }

    /// Before overwriting a shared-formula master cell (`<f t="shared" ref="..." si="k">`),
    /// materialize all follower cells sharing `si="k"` into standalone shifted `<f>` elements
    /// so Desktop Excel never sees orphaned shared-formula followers.
    fn materialize_shared_formula_if_master(&mut self, part: &str, coord: CellRef) -> Result<()> {
        self.ensure_sheet_index(part)?;
        let master_si = self.sheet_indices[part].shared_formulas.iter().find(|(_, (m_coord, _))| *m_coord == coord).map(|(si, (_, f))| (si.clone(), f.clone()));

        let Some((si, master_formula)) = master_si else { return Ok(()); };

        let all_cells: Vec<(CellRef, NodeId)> = self.sheet_indices[part].cells.iter().map(|(&c, &nid)| (c, nid)).collect();

        let tree = self.package.xml_mut(part)?;
        for (c_coord, cid) in all_cells {
            if c_coord == coord { continue; }
            let Some(fid) = tree.find_child_local(cid, "f") else { continue; };
            let is_follower = tree.element(fid).is_some_and(|el| el.attr("t") == Some("shared") && el.attr("si") == Some(si.as_str()));
            if is_follower {
                let shifted = shift_a1_formula(&master_formula, c_coord.row as i64 - coord.row as i64, c_coord.col as i64 - coord.col as i64);
                if let Some(el) = tree.element_mut(fid) {
                    el.remove_attr("t");
                    el.remove_attr("si");
                    el.remove_attr("ref");
                }
                tree.set_text(fid, shifted)?;
            }
        }

        if let Some(idx) = self.sheet_indices.get_mut(part) { idx.shared_formulas.remove(&si); }
        Ok(())
    }

    fn ensure_style_dates_loaded(&mut self) -> Result<&StyleDateMap> {
        if self.style_dates.is_none() {
            let map = if let Some(ref sp) = self.styles_part.clone() {
                if self.package.has_part(sp) { let tree = self.package.xml(sp)?; StyleDateMap::from_styles_xml(tree) } else { StyleDateMap::default() }
            } else { StyleDateMap::default() };
            self.style_dates = Some(map);
        }
        Ok(self.style_dates.as_ref().unwrap())
    }

    fn ensure_date_style(&mut self, kind: DateFormatKind) -> Result<Option<u32>> {
        if let Some(existing) = self.ensure_style_dates_loaded()?.find_style(kind) { return Ok(Some(existing)); }
        let Some(sp) = self.styles_part.clone() else { return Ok(None); };
        if !self.package.has_part(&sp) { return Ok(None); }

        let num_fmt_id = match kind { DateFormatKind::DateOnly => "14", DateFormatKind::DateTime => "22" };

        let new_idx = {
            let tree = self.package.xml_mut(&sp)?;
            let Some(root) = tree.root() else { return Ok(None); };
            let cell_xfs = match tree.find_child_local(root, "cellXfs") {
                Some(n) => n,
                None => {
                    let n = tree.create_element("cellXfs", vec![("count".into(), "0".into())])?;
                    tree.insert_in_schema_order(root, n);
                    n
                }
            };
            let existing_count = tree.find_children_local(cell_xfs, "xf").len();
            let xf = tree.create_element("xf", vec![
                ("numFmtId".into(), num_fmt_id.into()), ("fontId".into(), "0".into()), ("fillId".into(), "0".into()), ("borderId".into(), "0".into()),
                ("xfId".into(), "0".into()), ("applyNumberFormat".into(), "1".into()),
            ])?;
            tree.append_child(cell_xfs, xf);
            if let Some(el) = tree.element_mut(cell_xfs) { el.set_attr("count", (existing_count + 1).to_string()); }
            existing_count as u32
        };

        self.style_dates = None;
        self.ensure_style_dates_loaded()?;
        Ok(Some(new_idx))
    }

    fn ensure_sst_loaded(&mut self) -> Result<Option<&SharedStringsCache>> {
        if self.sst.is_some() { return Ok(self.sst.as_ref()); }
        let rels = self.package.relationships(&self.workbook_part)?;
        let Some(rel) = rels.iter().find(|r| r.rel_type == schema::REL_SHARED_STRINGS) else { return Ok(None); };
        let sst_path = package::resolve_target(&self.workbook_part, &rel.target);
        if !self.package.has_part(&sst_path) { return Ok(None); }
        let tree = self.package.xml(&sst_path)?;
        let mut entries = Vec::new();
        let mut plain_index = HashMap::new();
        if let Some(root) = tree.root() {
            for si in tree.find_children_local(root, "si") {
                let kids = tree.child_elements(si);
                let is_plain = kids.len() == 1 && tree.element(kids[0]).is_some_and(|e| e.local_name() == "t");
                let text = if is_plain { tree.text_content(kids[0]) } else { tree.deep_text_content(si) };
                let idx = entries.len();
                if is_plain { plain_index.entry(text.clone()).or_insert(idx); }
                entries.push(text);
            }
        }
        self.sst = Some(SharedStringsCache { part_path: sst_path, entries, plain_index });
        Ok(self.sst.as_ref())
    }

    fn intern_shared_string(&mut self, text: &str) -> Result<usize> {
        self.ensure_sst_loaded()?;

        if let Some(ref cache) = self.sst { if let Some(&idx) = cache.plain_index.get(text) { return Ok(idx); } }

        let sst_path = if let Some(ref cache) = self.sst { cache.part_path.clone() } else {
            let path = "xl/sharedStrings.xml".to_string();
            let xml =
                format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="{}" count="0" uniqueCount="0"/>"#, schema::NS_SPREADSHEETML);
            self.package.set_xml_part(&path, XmlTree::parse(xml.as_bytes())?);
            self.package.ensure_content_type_override(&path, schema::CT_SHARED_STRINGS)?;
            self.package.ensure_relationship(&self.workbook_part, schema::REL_SHARED_STRINGS, "sharedStrings.xml")?;
            self.sst = Some(SharedStringsCache { part_path: path.clone(), entries: Vec::new(), plain_index: HashMap::new() });
            path
        };

        let new_idx = {
            let cache = self.sst.as_mut().unwrap();
            let idx = cache.entries.len();
            cache.entries.push(text.to_string());
            cache.plain_index.insert(text.to_string(), idx);
            idx
        };
        let unique_count = self.sst.as_ref().unwrap().entries.len();

        let tree = self.package.xml_mut(&sst_path)?;
        let root = tree.root().ok_or_else(|| OxlError::Package("sharedStrings.xml missing <sst> root".into()))?;
        let si = tree.create_element("si", Vec::new())?;
        let mut t_attrs = Vec::new();
        if needs_xml_space_preserve(text) { t_attrs.push(("xml:space".into(), "preserve".into())); }
        let t = tree.create_element("t", t_attrs)?;
        tree.set_text(t, text)?;
        tree.append_child(si, t);
        tree.append_child(root, si);

        if let Some(root_el) = tree.element_mut(root) {
            let prev_count: usize = root_el.attr("count").and_then(|v| v.parse().ok()).unwrap_or(unique_count.saturating_sub(1));
            root_el.set_attr("count", (prev_count + 1).to_string());
            root_el.set_attr("uniqueCount", unique_count.to_string());
        }

        Ok(new_idx)
    }

    /// O(1) indexed cell read with transparent shared-formula resolution.
    fn read_cell(&mut self, sheet_name: &str, coord: CellRef) -> Result<CellInfo> {
        let part = self.sheet_part(sheet_name)?.to_string();
        let a1 = coord.to_a1();
        self.ensure_sheet_index(&part)?;

        enum RawCell {
            Missing, Present { t_attr: Option<String>, style: Option<u32>, formula: Option<String>, v_text: Option<String>, inline_text: Option<String> }
        }

        let cell_node = self.sheet_indices[&part].cells.get(&coord).copied();
        let raw = match cell_node {
            None => RawCell::Missing,
            Some(cid) => {
                let shared_map = &self.sheet_indices[&part].shared_formulas;
                let tree = self.package.xml(&part)?;
                let el = tree.element(cid).unwrap();
                let t_attr = el.attr("t").map(str::to_string);
                let style = el.attr("s").and_then(|s| s.parse::<u32>().ok());
                let formula = tree.find_child_local(cid, "f").and_then(|fid| resolve_formula_node(tree, fid, coord, shared_map));
                let v_text = tree.find_child_local(cid, "v").map(|vid| tree.text_content(vid));
                let inline_text = tree.find_child_local(cid, "is").map(|is_id| tree.deep_text_content(is_id));
                RawCell::Present { t_attr, style, formula, v_text, inline_text }
            }
        };

        let key = (sheet_name.to_string(), coord);
        let is_fresh = self.fresh_formulas.contains(&key);
        let is_unsupported = self.unsupported_formulas.contains(&key);
        let needs_recalc = self.change_log.needs_recalc;

        match raw {
            RawCell::Missing => Ok(CellInfo { cell_ref: a1, value: CellValue::Empty, formula: None, cached: None, stale: false, style_index: None }),
            RawCell::Present { t_attr, style, formula, v_text, inline_text } => {
                let decoded = self.decode_cell_value(t_attr.as_deref(), style, v_text, inline_text)?;
                if let Some(f) = formula {
                    let cached = match &decoded { CellValue::Empty => None, other => Some(other.clone()) };
                    let stale = if is_unsupported { true } else if is_fresh { false } else { cached.is_none() || needs_recalc };
                    Ok(CellInfo { cell_ref: a1, value: decoded, formula: Some(f), cached, stale, style_index: style })
                } else { Ok(CellInfo { cell_ref: a1, value: decoded, formula: None, cached: None, stale: false, style_index: style }) }
            }
        }
    }

    fn decode_cell_value(&mut self, t_attr: Option<&str>, style: Option<u32>, v_text: Option<String>, inline_text: Option<String>) -> Result<CellValue> {
        match t_attr {
            Some("s") => {
                let Some(idx_str) = v_text else { return Ok(CellValue::Empty); };
                let idx: usize = idx_str.trim().parse().map_err(|_| OxlError::Package(format!("invalid shared string index '{idx_str}'")))?;
                let cache =
                    self.ensure_sst_loaded()?.ok_or_else(|| OxlError::Package("cell references shared string but sharedStrings.xml is missing".into()))?;
                let text = cache.entries.get(idx).cloned().ok_or_else(|| OxlError::Package(format!("shared string index {idx} out of bounds")))?;
                Ok(CellValue::Text(text))
            }
            Some("inlineStr") => Ok(CellValue::Text(inline_text.unwrap_or_default())),
            Some("str") => Ok(CellValue::Text(v_text.unwrap_or_default())),
            Some("b") => Ok(CellValue::Bool(v_text.as_deref() == Some("1"))),
            Some("e") => Ok(CellValue::Error(v_text.unwrap_or_default())),
            None | Some("n") => match v_text {
                None => Ok(CellValue::Empty),
                Some(s) if s.trim().is_empty() => Ok(CellValue::Empty),
                Some(s) => {
                    let num: f64 = s.trim().parse().map_err(|_| OxlError::Package(format!("invalid numeric cell value '{s}'")))?;
                    if let Some(style_idx) = style {
                        let date_kind = self.ensure_style_dates_loaded()?.date_kind(style_idx);
                        if let Some(kind) = date_kind {
                            if let Some((y, m, d, hh, mm, ss)) = date::serial_to_ymdhms(num, self.date_1904) {
                                let has_time = hh != 0 || mm != 0 || ss != 0;
                                return Ok(if kind == DateFormatKind::DateTime || has_time {
                                    CellValue::DateTime { year: y, month: m, day: d, hour: hh, minute: mm, second: ss }
                                } else { CellValue::Date { year: y, month: m, day: d } });
                            }
                        }
                    }
                    Ok(CellValue::Number(num))
                }
            },
            Some(other) => Ok(CellValue::Text(v_text.unwrap_or_else(|| other.to_string()))),
        }
    }

    /// Find or canonically insert `<c r="...">` while keeping `SheetIndex` synchronized.
    fn get_or_insert_indexed_cell(&mut self, part: &str, coord: CellRef, default_style: Option<u32>) -> Result<NodeId> {
        self.ensure_sheet_index(part)?;
        if let Some(&cid) = self.sheet_indices[part].cells.get(&coord) { return Ok(cid); }

        let existing_row = self.sheet_indices[part].rows.get(&coord.row).copied();
        let tree = self.package.xml_mut(part)?;

        let row_id = match existing_row {
            Some(rid) => rid,
            None => {
                let root = tree.root().ok_or_else(|| OxlError::Package("worksheet missing root element".into()))?;
                let sheet_data = match tree.find_child_local(root, "sheetData") {
                    Some(sd) => sd,
                    None => {
                        let sd = tree.create_element("sheetData", Vec::new())?;
                        tree.insert_in_schema_order(root, sd);
                        sd
                    }
                };
                let mut row_insert_idx = tree.node(sheet_data).children.len();
                for (i, &child_id) in tree.node(sheet_data).children.iter().enumerate() {
                    if let Some(el) = tree.element(child_id) {
                        if el.local_name() == "row" {
                            if let Some(rn) = el.attr("r").and_then(|v| v.parse::<u32>().ok()) { if rn > coord.row { row_insert_idx = i; break; } }
                        }
                    }
                }
                let new_row = tree.create_element("row", vec![("r".into(), coord.row.to_string())])?;
                tree.insert_child_at(sheet_data, row_insert_idx, new_row);
                new_row
            }
        };

        let mut cell_insert_idx = tree.node(row_id).children.len();
        for (i, &child_id) in tree.node(row_id).children.iter().enumerate() {
            if let Some(el) = tree.element(child_id) {
                if el.local_name() == "c" {
                    if let Some(existing) = el.attr("r").and_then(|r| CellRef::parse(r).ok()) { if existing.col > coord.col { cell_insert_idx = i; break; } }
                }
            }
        }

        let mut attrs = vec![("r".into(), coord.to_a1())];
        if let Some(s) = default_style { attrs.push(("s".into(), s.to_string())); }
        let new_cell = tree.create_element("c", attrs)?;
        tree.insert_child_at(row_id, cell_insert_idx, new_cell);

        if let Some(idx) = self.sheet_indices.get_mut(part) {
            idx.rows.insert(coord.row, row_id);
            idx.cells.insert(coord, new_cell);
            idx.expand_bounds(coord);
        }

        Ok(new_cell)
    }

    fn write_cell_value(&mut self, sheet_name: &str, coord: CellRef, value: CellValue, default_style: Option<u32>) -> Result<()> {
        let old = self.read_cell(sheet_name, coord)?;
        let part = self.sheet_part(sheet_name)?.to_string();
        let date_1904 = self.date_1904;

        // Protect any shared-formula followers before modifying this cell.
        self.materialize_shared_formula_if_master(&part, coord)?;

        let sst_idx = match &value { CellValue::Text(s) => Some(self.intern_shared_string(s)?), _ => None };

        let auto_date_style = match &value {
            CellValue::Date { .. } | CellValue::DateTime { .. } => {
                let effective_style = old.style_index.or(default_style);
                let already_date = effective_style.and_then(|s| self.ensure_style_dates_loaded().ok()?.date_kind(s)).is_some();
                if already_date { None } else {
                    let kind = match value { CellValue::Date { .. } => DateFormatKind::DateOnly, _ => DateFormatKind::DateTime };
                    self.ensure_date_style(kind)?
                }
            }
            _ => None,
        };

        let had_formula = old.formula.is_some();
        let cell_id = self.get_or_insert_indexed_cell(&part, coord, default_style)?;

        {
            let tree = self.package.xml_mut(&part)?;

            if let Some(ds) = auto_date_style { if let Some(el) = tree.element_mut(cell_id) { el.set_attr("s", ds.to_string()); } }

            for tag in ["f", "v", "is"] { let kids = tree.find_children_local(cell_id, tag); for k in kids { tree.remove_node(k); } }

            write_cell_v_node(tree, cell_id, &value, sst_idx, date_1904)?;

            expand_sheet_dimension(tree, coord)?;
        }

        if had_formula { self.invalidate_calc_chain()?; }

        self.fresh_formulas.clear();
        self.unsupported_formulas.remove(&(sheet_name.to_string(), coord));
        self.change_log.needs_recalc = true;
        self.change_log.record_cell(sheet_name, coord.to_a1(), "value", old.value.as_display_string(), value.as_display_string());
        Ok(())
    }

    fn write_cell_formula(&mut self, sheet_name: &str, coord: CellRef, formula: &str, default_style: Option<u32>) -> Result<()> {
        let old = self.read_cell(sheet_name, coord)?;
        let part = self.sheet_part(sheet_name)?.to_string();
        let clean_formula = formula.strip_prefix('=').unwrap_or(formula).trim();

        // Protect any shared-formula followers before replacing this cell's formula.
        self.materialize_shared_formula_if_master(&part, coord)?;
        let cell_id = self.get_or_insert_indexed_cell(&part, coord, default_style)?;

        {
            let tree = self.package.xml_mut(&part)?;

            for tag in ["f", "v", "is"] { let kids = tree.find_children_local(cell_id, tag); for k in kids { tree.remove_node(k); } }
            if let Some(el) = tree.element_mut(cell_id) { el.remove_attr("t"); }

            let f = tree.create_element("f", Vec::new())?;
            tree.set_text(f, clean_formula)?;
            tree.insert_in_schema_order(cell_id, f);

            expand_sheet_dimension(tree, coord)?;
        }

        self.invalidate_calc_chain()?;
        self.fresh_formulas.clear();
        self.unsupported_formulas.remove(&(sheet_name.to_string(), coord));
        self.change_log.needs_recalc = true;
        self.change_log.record_cell(sheet_name, coord.to_a1(), "formula", old.formula.map(|f| format!("={f}")), Some(format!("={clean_formula}")));
        Ok(())
    }

    fn invalidate_calc_chain(&mut self) -> Result<()> {
        let wb_part = self.workbook_part.clone();
        let rels = self.package.relationships(&wb_part)?;
        for rel in rels {
            if rel.rel_type == schema::REL_CALC_CHAIN {
                let target = package::resolve_target(&wb_part, &rel.target);
                self.package.remove_part(&target);
                self.package.remove_content_type_override(&target)?;
            }
        }
        self.package.remove_relationships_of_type(&wb_part, schema::REL_CALC_CHAIN)?;

        let wb_tree = self.package.xml_mut(&wb_part)?;
        if let Some(root) = wb_tree.root() {
            if let Some(calc_pr) = wb_tree.find_child_local(root, "calcPr") {
                if let Some(el) = wb_tree.element_mut(calc_pr) { el.set_attr("fullCalcOnLoad", "1"); }
            } else {
                let calc_pr = wb_tree.create_element("calcPr", vec![("fullCalcOnLoad".into(), "1".into())])?;
                wb_tree.insert_in_schema_order(root, calc_pr);
            }
        }
        Ok(())
    }

    fn discover_tables(&mut self) -> Result<Vec<TableMeta>> {
        let sheets = self.sheets.clone();
        let mut out = Vec::new();
        for s in sheets {
            let rels = self.package.relationships(&s.part_path)?;
            let rel_map: HashMap<String, String> =
                rels.into_iter().filter(|r| r.rel_type == schema::REL_TABLE).map(|r| (r.id, package::resolve_target(&s.part_path, &r.target))).collect();

            if rel_map.is_empty() { continue; }

            let table_rel_ids: Vec<String> = {
                let stree = self.package.xml(&s.part_path)?;
                let mut ids = Vec::new();
                if let Some(root) = stree.root() {
                    if let Some(tp) = stree.find_child_local(root, "tableParts") {
                        for child in stree.find_children_local(tp, "tablePart") {
                            if let Some(rid) = stree.element(child).and_then(|e| e.attr_local("id")) { ids.push(rid.to_string()); }
                        }
                    }
                }
                ids
            };

            for rid in table_rel_ids {
                let Some(tpath) = rel_map.get(&rid) else { continue; };
                let ttree = self.package.xml(tpath)?;
                let root = ttree.root().ok_or_else(|| OxlError::Package(format!("{tpath} missing <table> root")))?;
                let el = ttree.element(root).unwrap();
                let name = el.attr("name").or_else(|| el.attr("displayName")).unwrap_or("Table").to_string();
                let display_name = el.attr("displayName").unwrap_or(&name).to_string();
                let ref_str = el.attr("ref").ok_or_else(|| OxlError::Package(format!("table '{name}' missing ref")))?;
                let range = RangeRef::parse(ref_str)?;
                let header_row_count: u32 = el.attr("headerRowCount").and_then(|v| v.parse().ok()).unwrap_or(1);
                let totals_row_count: u32 = el.attr("totalsRowCount").and_then(|v| v.parse().ok()).unwrap_or(0);

                let mut columns = Vec::new();
                let mut column_formulas = Vec::new();
                if let Some(tcols) = ttree.find_child_local(root, "tableColumns") {
                    for tc in ttree.find_children_local(tcols, "tableColumn") {
                        if let Some(col_name) = ttree.element(tc).and_then(|e| e.attr("name")) {
                            columns.push(col_name.to_string());
                            let calc_f =
                                ttree.find_child_local(tc, "calculatedColumnFormula").map(|fid| ttree.text_content(fid)).filter(|s| !s.trim().is_empty());
                            column_formulas.push(calc_f);
                        }
                    }
                }

                out.push(TableMeta { name, display_name, sheet_name: s.name.clone(), sheet_part: s.part_path.clone(), table_part: tpath.clone(), range,
                    header_row_count, totals_row_count, columns, column_formulas });
            }
        }
        Ok(out)
    }

    fn find_table(&mut self, name: &str) -> Result<TableMeta> {
        let tables = self.discover_tables()?;
        tables.iter().find(|t| t.name == name || t.display_name == name).cloned().ok_or_else(|| {
            let names: Vec<_> = tables.iter().map(|t| t.name.as_str()).collect();
            OxlError::NotFound(format!("table '{name}' not found (available: {names:?})"))
        })
    }

    fn read_table_rows(&mut self, meta: &TableMeta) -> Result<Vec<TableRowData>> {
        let mut out = Vec::new();
        let first = meta.first_data_row();
        let last = meta.last_data_row();
        if first > last { return Ok(out); }
        for r in first..=last {
            let mut values = Vec::with_capacity(meta.columns.len());
            for (i, col_name) in meta.columns.iter().enumerate() {
                let coord = CellRef { row: r, col: meta.range.start.col + i as u32 };
                let info = self.read_cell(&meta.sheet_name, coord)?;
                values.push((col_name.clone(), info.value));
            }
            out.push(TableRowData { excel_row: r, values });
        }
        Ok(out)
    }
}

/// Resolve an `<f>` node's formula text, transparently expanding `<f t="shared" si="..."/>` followers.
fn resolve_formula_node(tree: &XmlTree, fid: NodeId, coord: CellRef, shared_map: &HashMap<String, (CellRef, String)>) -> Option<String> {
    let text = tree.text_content(fid);
    if !text.trim().is_empty() { return Some(text); }
    let el = tree.element(fid)?;
    if el.attr("t") == Some("shared") {
        let si = el.attr("si")?;
        let (master_coord, master_formula) = shared_map.get(si)?;
        return Some(shift_a1_formula(master_formula, coord.row as i64 - master_coord.row as i64, coord.col as i64 - master_coord.col as i64));
    }
    None
}

/// Shift relative A1 cell references in `formula` by `(drow, dcol)`.
///
/// Respects `$` column/row anchors, ignores quoted string literals, and leaves
/// structured table references (`[@Netto]`) untouched.
pub(crate) fn shift_a1_formula(formula: &str, drow: i64, dcol: i64) -> String {
    if (drow == 0 && dcol == 0) || formula.is_empty() { return formula.to_string(); }
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 8);
    let mut i = 0;
    let mut in_quotes = false;
    let mut bracket_depth = 0usize;

    while i < bytes.len() {
        let b = bytes[i];
        if b == b'"' {
            in_quotes = !in_quotes;
            out.push('"');
            i += 1;
            continue;
        }
        if in_quotes {
            let ch = formula[i..].chars().next().unwrap();
            out.push(ch);
            i += ch.len_utf8();
            continue;
        }
        if b == b'[' {
            bracket_depth += 1;
            out.push('[');
            i += 1;
            continue;
        }
        if b == b']' && bracket_depth > 0 {
            bracket_depth -= 1;
            out.push(']');
            i += 1;
            continue;
        }
        if bracket_depth > 0 {
            let ch = formula[i..].chars().next().unwrap();
            out.push(ch);
            i += ch.len_utf8();
            continue;
        }

        let start = i;
        let prev_is_ident = start > 0 && (bytes[start - 1].is_ascii_alphanumeric() || bytes[start - 1] == b'_' || bytes[start - 1] == b'.');
        if !prev_is_ident && (b == b'$' || b.is_ascii_alphabetic()) {
            let mut j = start;
            let col_anchored = bytes[j] == b'$';
            if col_anchored { j += 1; }
            let col_start = j;
            while j < bytes.len() && bytes[j].is_ascii_alphabetic() { j += 1; }
            let col_len = j - col_start;
            if (1..=3).contains(&col_len) && j < bytes.len() {
                let row_anchored = bytes[j] == b'$';
                if row_anchored { j += 1; }
                let row_start = j;
                while j < bytes.len() && bytes[j].is_ascii_digit() { j += 1; }
                let after_ok = j == bytes.len() || (!bytes[j].is_ascii_alphanumeric() && bytes[j] != b'(' && bytes[j] != b'_' && bytes[j] != b'!');
                if j > row_start && after_ok {
                    if let (Ok(col_num), Ok(row_num)) = (CellRef::parse_col(&formula[col_start..col_start + col_len]), formula[row_start..j].parse::<i64>()) {
                        if row_num > 0 {
                            let new_col = if col_anchored { col_num } else { (col_num as i64 + dcol).clamp(1, CellRef::MAX_COL as i64) as u32 };
                            let new_row = if row_anchored { row_num } else { (row_num + drow).clamp(1, CellRef::MAX_ROW as i64) };
                            if col_anchored { out.push('$'); }
                            out.push_str(&CellRef::col_letters(new_col));
                            if row_anchored { out.push('$'); }
                            out.push_str(&new_row.to_string());
                            i = j;
                            continue;
                        }
                    }
                }
            }
        }

        let ch = formula[i..].chars().next().unwrap();
        out.push(ch);
        i += ch.len_utf8();
    }
    out
}

fn expand_sheet_dimension(tree: &mut XmlTree, coord: CellRef) -> Result<()> {
    let Some(root) = tree.root() else { return Ok(()); };
    if let Some(dim_id) = tree.find_child_local(root, "dimension") {
        let current = tree.element(dim_id).and_then(|e| e.attr("ref")).and_then(|s| RangeRef::parse(s).ok());
        if let Some(mut range) = current {
            let before = range;
            range.expand_to_include(coord);
            if range != before { if let Some(el) = tree.element_mut(dim_id) { el.set_attr("ref", range.to_a1()); } }
        }
    }
    Ok(())
}

/// Recursively validate compiled SDK child-element ordering and required attributes.
fn validate_tree_schema(part_name: &str, tree: &XmlTree, errors: &mut Vec<String>) {
    let Some(root) = tree.root() else { errors.push(format!("{part_name}: missing root element")); return; };
    validate_node_recursive(part_name, tree, root, errors);
}

fn validate_node_recursive(part_name: &str, tree: &XmlTree, node_id: NodeId, errors: &mut Vec<String>) {
    let Some(el) = tree.element(node_id) else { return; };
    let local = el.local_name();

    for &req_attr in schema::required_attrs_for(local) {
        if el.attr_local(req_attr).is_none() { errors.push(format!("{part_name}: <{local}> is missing required attribute '{req_attr}'")); }
    }

    let kids = tree.child_elements(node_id);
    if schema::child_order_for(local).is_some() {
        let mut max_slot: Option<(usize, String)> = None;
        for &cid in &kids {
            if let Some(cel) = tree.element(cid) {
                let child_local = cel.local_name();
                if let Some(slot) = schema::child_slot(local, child_local) {
                    if let Some((prev_slot, ref prev_name)) = max_slot {
                        if slot < prev_slot {
                            errors.push(format!(
                                "{part_name}: <{child_local}> appears after <{prev_name}> inside <{local}>, violating SpreadsheetML schema order"
                            ));
                        }
                    }
                    max_slot = Some((slot, child_local.to_string()));
                }
            }
        }
    }

    for cid in kids { validate_node_recursive(part_name, tree, cid, errors); }
}

fn needs_xml_space_preserve(s: &str) -> bool {
    s.starts_with(char::is_whitespace) || s.ends_with(char::is_whitespace) || s.contains('\n') || s.contains('\r') || s.contains('\t')
}

pub(crate) fn format_number(n: f64) -> String { if n.fract() == 0.0 && n.abs() < 1e15 { format!("{}", n as i64) } else { format!("{n}") } }

fn validate_sheet_name(name: &str) -> Result<()> {
    if name.is_empty() || name.chars().count() > 31 { return Err(OxlError::InvalidRef(format!("sheet name '{name}' must be 1..=31 characters"))); }
    if name.chars().any(|c| matches!(c, ':' | '\\' | '/' | '?' | '*' | '[' | ']')) {
        return Err(OxlError::InvalidRef(format!("sheet name '{name}' contains forbidden characters")));
    }
    Ok(())
}

fn write_cell_v_node(tree: &mut XmlTree, cid: NodeId, val: &CellValue, sst_idx: Option<usize>, date_1904: bool) -> Result<()> {
    let (t_attr, text): (Option<&str>, Option<String>) = match val {
        CellValue::Empty => (None, None),
        CellValue::Number(n) => (None, Some(format_number(*n))),
        CellValue::Date { year, month, day } => (None, Some(format_number(date::ymdhms_to_serial(*year, *month, *day, 0, 0, 0, date_1904)))),
        CellValue::DateTime { year, month, day, hour, minute, second } => {
            (None, Some(format_number(date::ymdhms_to_serial(*year, *month, *day, *hour, *minute, *second, date_1904))))
        }
        CellValue::Text(s) => match sst_idx { Some(idx) => (Some("s"), Some(idx.to_string())), None => (Some("str"), Some(s.clone())) },
        CellValue::Bool(b) => (Some("b"), Some(if *b { "1" } else { "0" }.into())),
        CellValue::Error(e) => (Some("e"), Some(e.clone())),
    };
    if let Some(el) = tree.element_mut(cid) { if let Some(t) = t_attr { el.set_attr("t", t); } else { el.remove_attr("t"); } }
    if let Some(txt) = text {
        let v = tree.create_element("v", Vec::new())?;
        tree.set_text(v, txt)?;
        tree.insert_in_schema_order(cid, v);
    }
    Ok(())
}

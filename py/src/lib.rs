use oxl::calc::CalcIssue;
use oxl::error::OxlError;
use oxl::workbook::{CellInfo, CellValue, RangeCellInput, Workbook};
use pyo3::create_exception;
use pyo3::exceptions::{PyException, PyKeyError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{PyBool, PyBytes, PyDict, PyFloat, PyInt, PyList, PyString};
use std::collections::HashMap;

create_exception!(oxl._native, PyOxlError, PyException);
create_exception!(oxl._native, PyNotFoundError, PyOxlError);
create_exception!(oxl._native, PyDuplicateKeyError, PyOxlError);
create_exception!(oxl._native, PyUnsupportedError, PyOxlError);

fn to_py_err(err: OxlError) -> PyErr {
    match err {
        OxlError::NotFound(msg) => PyNotFoundError::new_err(msg), OxlError::DuplicateKey(msg) => PyDuplicateKeyError::new_err(msg),
        OxlError::Unsupported(msg) => PyUnsupportedError::new_err(msg), OxlError::InvalidRef(msg) => PyValueError::new_err(msg),
        other => PyOxlError::new_err(other.to_string())
    }
}

fn cell_value_to_py<'py>(py: Python<'py>, val: &CellValue) -> PyResult<PyObject> {
    Ok(match val {
        CellValue::Empty => py.None(),
        CellValue::Text(s) => s.into_pyobject(py)?.into_any().unbind(),
        CellValue::Number(n) => {
            if n.fract() == 0.0 && *n >= (i64::MIN as f64) && *n <= (i64::MAX as f64) { (*n as i64).into_pyobject(py)?.into_any().unbind() }
            else { (*n).into_pyobject(py)?.into_any().unbind() }
        }
        CellValue::Bool(b) => (*b).into_pyobject(py)?.to_owned().into_any().unbind(),
        CellValue::Error(e) => e.into_pyobject(py)?.into_any().unbind(),
        CellValue::Date { year, month, day } => { let dt_mod = py.import("datetime")?; dt_mod.getattr("date")?.call1((*year, *month, *day))?.unbind() }
        CellValue::DateTime { year, month, day, hour, minute, second } => {
            let dt_mod = py.import("datetime")?;
            dt_mod.getattr("datetime")?.call1((*year, *month, *day, *hour, *minute, *second))?.unbind()
        }
    })
}

fn py_to_cell_value(obj: &Bound<'_, PyAny>) -> PyResult<CellValue> {
    if obj.is_none() { return Ok(CellValue::Empty); }
    // Check bool BEFORE int because bool subclasses int in Python.
    if obj.is_instance_of::<PyBool>() { return Ok(CellValue::Bool(obj.extract::<bool>()?)); }
    if obj.is_instance_of::<PyInt>() { return Ok(CellValue::Number(obj.extract::<i64>()? as f64)); }
    if obj.is_instance_of::<PyFloat>() { return Ok(CellValue::Number(obj.extract::<f64>()?)); }
    if obj.is_instance_of::<PyString>() { return Ok(CellValue::Text(obj.extract::<String>()?)); }

    // Check datetime.datetime BEFORE datetime.date (datetime subclasses date in Python).
    let py = obj.py();
    let dt_mod = py.import("datetime")?;
    let dt_cls = dt_mod.getattr("datetime")?;
    if obj.is_instance(&dt_cls)? {
        return Ok(CellValue::DateTime { year: obj.getattr("year")?.extract()?, month: obj.getattr("month")?.extract()?, day: obj.getattr("day")?.extract()?,
            hour: obj.getattr("hour")?.extract()?, minute: obj.getattr("minute")?.extract()?, second: obj.getattr("second")?.extract()? });
    }
    let date_cls = dt_mod.getattr("date")?;
    if obj.is_instance(&date_cls)? {
        return Ok(CellValue::Date { year: obj.getattr("year")?.extract()?, month: obj.getattr("month")?.extract()?, day: obj.getattr("day")?.extract()? });
    }

    Err(PyValueError::new_err(format!("unsupported cell value type: {}", obj.get_type().name()?)))
}

fn cell_info_to_dict<'py>(py: Python<'py>, info: &CellInfo) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("ref", &info.cell_ref)?;
    d.set_item("value", cell_value_to_py(py, &info.value)?)?;
    d.set_item("formula", &info.formula)?;
    match &info.cached { Some(c) => d.set_item("cached", cell_value_to_py(py, c)?)?, None => d.set_item("cached", py.None())? }
    d.set_item("stale", info.stale)?;
    d.set_item("style_index", info.style_index)?;
    Ok(d)
}

fn calc_issues_to_py<'py>(py: Python<'py>, issues: &[CalcIssue]) -> PyResult<Bound<'py, PyList>> {
    let list = PyList::empty(py);
    for issue in issues {
        let d = PyDict::new(py);
        d.set_item("sheet", &issue.sheet)?;
        d.set_item("ref", &issue.cell_ref)?;
        d.set_item("reason", &issue.reason)?;
        list.append(d)?;
    }
    Ok(list)
}

#[pyclass(name = "NativeWorkbook")]
pub struct PyWorkbook { inner: Workbook }

#[pymethods]
impl PyWorkbook {
    #[staticmethod]
    fn open(path: &str) -> PyResult<Self> { let wb = Workbook::open(path).map_err(to_py_err)?; Ok(Self { inner: wb }) }

    #[staticmethod]
    fn from_bytes(data: &[u8]) -> PyResult<Self> { let wb = Workbook::from_bytes(data.to_vec()).map_err(to_py_err)?; Ok(Self { inner: wb }) }

    #[staticmethod]
    fn new() -> PyResult<Self> { let wb = Workbook::new().map_err(to_py_err)?; Ok(Self { inner: wb }) }

    fn sheet_names(&self) -> Vec<String> { self.inner.sheet_names() }
    fn add_sheet(&self, name: &str) -> PyResult<()> { self.inner.add_sheet(name).map_err(to_py_err) }
    fn remove_sheet(&self, name: &str) -> PyResult<()> { self.inner.remove_sheet(name).map_err(to_py_err) }
    fn rename_sheet(&self, old_name: &str, new_name: &str) -> PyResult<()> { self.inner.rename_sheet(old_name, new_name).map_err(to_py_err) }
    fn clear_range(&self, sheet: &str, ref_a1: &str) -> PyResult<usize> { self.inner.clear_range(sheet, ref_a1).map_err(to_py_err) }
    fn occupied_cells(&self, sheet: &str) -> PyResult<Vec<String>> {
        Ok(self.inner.occupied_cells(sheet).map_err(to_py_err)?.into_iter().map(|c| c.to_a1()).collect())
    }

    fn sheet_dimension(&self, sheet: &str) -> PyResult<Option<String>> { self.inner.sheet_dimension(sheet).map_err(to_py_err) }

    fn defined_names<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyDict>> {
        let d = PyDict::new(py);
        for dn in self.inner.defined_names() { d.set_item(dn.name, dn.formula)?; }
        Ok(d)
    }

    fn part_names(&self) -> Vec<String> { self.inner.part_names() }

    fn read_part_bytes<'py>(&self, py: Python<'py>, part: &str) -> PyResult<Bound<'py, PyBytes>> {
        let bytes = self.inner.read_part_bytes(part).map_err(to_py_err)?;
        Ok(PyBytes::new(py, &bytes))
    }

    fn to_bytes<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyBytes>> {
        let bytes = self.inner.to_bytes().map_err(to_py_err)?;
        Ok(PyBytes::new(py, &bytes))
    }

    fn save(&self, path: &str) -> PyResult<()> { self.inner.save(path).map_err(to_py_err) }

    fn get_cell<'py>(&self, py: Python<'py>, sheet: &str, a1: &str) -> PyResult<Bound<'py, PyDict>> {
        let info = self.inner.get_cell(sheet, a1).map_err(to_py_err)?;
        cell_info_to_dict(py, &info)
    }

    fn get_range<'py>(&self, py: Python<'py>, sheet: &str, range_a1: &str) -> PyResult<Bound<'py, PyList>> {
        let grid = self.inner.get_range(sheet, range_a1).map_err(to_py_err)?;
        let outer = PyList::empty(py);
        for row in &grid {
            let inner = PyList::empty(py);
            for cell in row { inner.append(cell_info_to_dict(py, cell)?)?; }
            outer.append(inner)?;
        }
        Ok(outer)
    }

    fn set_range(&self, sheet: &str, range_a1: &str, rows: &Bound<'_, PyAny>) -> PyResult<()> {
        let mut parsed_rows = Vec::new();
        for row_obj in rows.try_iter()? {
            let row_obj = row_obj?;
            let mut parsed_row = Vec::new();
            for item in row_obj.try_iter()? {
                let item = item?;
                if item.is_instance_of::<PyString>() {
                    let s: String = item.extract()?;
                    if s.starts_with('=') { parsed_row.push(RangeCellInput::Formula(s)); } else { parsed_row.push(RangeCellInput::Value(CellValue::Text(s))); }
                } else { parsed_row.push(RangeCellInput::Value(py_to_cell_value(&item)?)); }
            }
            parsed_rows.push(parsed_row);
        }
        self.inner.set_range(sheet, range_a1, parsed_rows).map_err(to_py_err)
    }

    fn set_cell_value(&self, sheet: &str, a1: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let cv = py_to_cell_value(value)?;
        self.inner.set_cell_value(sheet, a1, cv).map_err(to_py_err)
    }

    fn set_cell_formula(&self, sheet: &str, a1: &str, formula: &str) -> PyResult<()> { self.inner.set_cell_formula(sheet, a1, formula).map_err(to_py_err) }

    fn recalculate<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyDict>> {
        let report = self.inner.recalculate().map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("evaluated", report.evaluated)?;
        d.set_item("unsupported", calc_issues_to_py(py, &report.unsupported)?)?;
        d.set_item("errors", calc_issues_to_py(py, &report.errors)?)?;
        d.set_item("cycles", calc_issues_to_py(py, &report.cycles)?)?;
        Ok(d)
    }

    #[pyo3(signature = (sheet, a1, recursive=true))]
    fn dependents(&self, sheet: &str, a1: &str, recursive: bool) -> PyResult<Vec<(String, String)>> {
        self.inner.dependents_ex(sheet, a1, recursive).map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, a1, recursive=true))]
    fn precedents(&self, sheet: &str, a1: &str, recursive: bool) -> PyResult<Vec<(String, String)>> {
        self.inner.precedents(sheet, a1, recursive).map_err(to_py_err)
    }

    #[pyo3(signature = (sheet, a1, max_depth=8))]
    fn trace<'py>(&self, py: Python<'py>, sheet: &str, a1: &str, max_depth: usize) -> PyResult<Bound<'py, PyDict>> {
        let node = self.inner.trace(sheet, a1, max_depth).map_err(to_py_err)?;
        trace_to_py(py, &node)
    }

    fn audit<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyDict>> {
        let rep = self.inner.audit().map_err(to_py_err)?;
        let d = PyDict::new(py);
        let stale = PyList::empty(py);
        for s in &rep.stale_mismatches {
            let sd = PyDict::new(py);
            sd.set_item("sheet", &s.sheet)?;
            sd.set_item("ref", &s.cell_ref)?;
            sd.set_item("formula", &s.formula)?;
            sd.set_item("cached", &s.cached)?;
            sd.set_item("computed", &s.computed)?;
            sd.set_item("delta", s.delta)?;
            stale.append(sd)?;
        }
        d.set_item("stale_mismatches", stale)?;
        d.set_item("missing_caches", audit_cells_to_py(py, &rep.missing_caches)?)?;
        d.set_item("error_values", audit_cells_to_py(py, &rep.error_values)?)?;
        let ext = PyList::empty(py);
        for e in &rep.external_links {
            let ed = PyDict::new(py);
            ed.set_item("source", &e.source)?;
            ed.set_item("target", &e.target)?;
            ext.append(ed)?;
        }
        d.set_item("external_links", ext)?;
        d.set_item("unresolved_refs", audit_cells_to_py(py, &rep.unresolved_refs)?)?;
        let unsup = PyList::empty(py);
        for u in &rep.unsupported_impacts {
            let ud = PyDict::new(py);
            ud.set_item("sheet", &u.sheet)?;
            ud.set_item("ref", &u.cell_ref)?;
            ud.set_item("formula", &u.formula)?;
            ud.set_item("reason", &u.reason)?;
            ud.set_item("affected_dependents", &u.affected_dependents)?;
            unsup.append(ud)?;
        }
        d.set_item("unsupported_impacts", unsup)?;
        let inc = PyList::empty(py);
        for f in &rep.formula_inconsistencies {
            let fd = PyDict::new(py);
            fd.set_item("sheet", &f.sheet)?;
            fd.set_item("ref", &f.cell_ref)?;
            fd.set_item("formula", &f.formula)?;
            fd.set_item("expected_formula", &f.expected_formula)?;
            fd.set_item("region", &f.region)?;
            inc.append(fd)?;
        }
        d.set_item("formula_inconsistencies", inc)?;
        let sums = PyList::empty(py);
        for sc in &rep.sum_checks {
            let sd = PyDict::new(py);
            sd.set_item("sheet", &sc.sheet)?;
            sd.set_item("ref", &sc.cell_ref)?;
            sd.set_item("formula", &sc.formula)?;
            sd.set_item("kind", &sc.kind)?;
            sd.set_item("detail", &sc.detail)?;
            sums.append(sd)?;
        }
        d.set_item("sum_checks", sums)?;
        d.set_item("summary", rep.summary)?;
        Ok(d)
    }

    fn sheet_stats<'py>(&self, py: Python<'py>, sheet: &str) -> PyResult<Bound<'py, PyDict>> {
        let st = self.inner.sheet_stats(sheet).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("sheet", st.sheet)?;
        d.set_item("rows", st.rows)?;
        d.set_item("cols", st.cols)?;
        d.set_item("non_empty_cells", st.non_empty_cells)?;
        d.set_item("formula_cells", st.formula_cells)?;
        d.set_item("dimension", st.dimension)?;
        let cols = PyList::empty(py);
        for c in st.columns {
            let cd = PyDict::new(py);
            cd.set_item("col", c.col)?;
            cd.set_item("col_letter", c.col_letter)?;
            cd.set_item("header", c.header)?;
            cd.set_item("count", c.count)?;
            cd.set_item("numeric_count", c.numeric_count)?;
            cd.set_item("sum", c.sum)?;
            cd.set_item("min", c.min)?;
            cd.set_item("max", c.max)?;
            cols.append(cd)?;
        }
        d.set_item("columns", cols)?;
        Ok(d)
    }

    #[pyo3(signature = (sheet, cols, row_start=None, row_end=None))]
    fn read_columns<'py>(&self, py: Python<'py>, sheet: &str, cols: Vec<String>, row_start: Option<u32>, row_end: Option<u32>) -> PyResult<Bound<'py, PyDict>> {
        let sl = self.inner.read_columns(sheet, &cols, row_start, row_end).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("sheet", sl.sheet)?;
        d.set_item("columns", sl.columns)?;
        d.set_item("total_rows", sl.total_rows)?;
        d.set_item("rows", rows_vals_refs_to_py(py, sl.rows.into_iter().map(|r| (Some(r.row), r.values, r.refs)))?)?;
        Ok(d)
    }

    #[pyo3(signature = (sheet, region=None, select=None, filters=None, group_by=None, aggs=None, limit=None, offset=0))]
    fn query_sheet<'py>(
        &self, py: Python<'py>, sheet: &str, region: Option<String>, select: Option<Vec<String>>, filters: Option<&Bound<'py, PyList>>,
        group_by: Option<Vec<String>>, aggs: Option<&Bound<'py, PyList>>, limit: Option<usize>, offset: usize) -> PyResult<Bound<'py, PyDict>> {
        let mut parsed_filters = Vec::new();
        if let Some(flist) = filters {
            for item in flist.iter() {
                let t = item.extract::<(String, String, Bound<'py, PyAny>)>()?;
                parsed_filters.push(oxl::QueryFilter { column: t.0, op: t.1, value: py_to_cell_value(&t.2)? });
            }
        }
        let mut parsed_aggs = Vec::new();
        if let Some(alist) = aggs {
            for item in alist.iter() {
                let d = item.downcast::<PyDict>()?;
                let column: String = d.get_item("column")?.ok_or_else(|| PyValueError::new_err("agg missing 'column'"))?.extract()?;
                let op: String = d.get_item("op")?.ok_or_else(|| PyValueError::new_err("agg missing 'op'"))?.extract()?;
                let alias: Option<String> = match d.get_item("alias")? { Some(v) if !v.is_none() => Some(v.extract()?), _ => None };
                parsed_aggs.push(oxl::QueryAgg { column, op, alias });
            }
        }
        let opts = oxl::QueryOptions { region, select: select.unwrap_or_default(), filters: parsed_filters, group_by: group_by.unwrap_or_default(),
            aggs: parsed_aggs, limit, offset };
        let res = self.inner.query_sheet(sheet, opts).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("sheet", res.sheet)?;
        d.set_item("columns", res.columns)?;
        d.set_item("total_matched", res.total_matched)?;
        d.set_item("truncated", res.truncated)?;
        d.set_item("rows", rows_vals_refs_to_py(py, res.rows.into_iter().map(|r| (r.row, r.values, r.refs)))?)?;
        Ok(d)
    }

    fn detect_tables<'py>(&self, py: Python<'py>, sheet: &str) -> PyResult<Bound<'py, PyList>> {
        let out = PyList::empty(py);
        for t in self.inner.detect_tables(sheet).map_err(to_py_err)? {
            let td = PyDict::new(py);
            td.set_item("ref", t.ref_a1)?;
            td.set_item("header_row", t.header_row)?;
            td.set_item("headers", t.headers)?;
            td.set_item("row_count", t.row_count)?;
            td.set_item("col_count", t.col_count)?;
            td.set_item("repeated_header_rows", t.repeated_header_rows)?;
            out.append(td)?;
        }
        Ok(out)
    }

    #[pyo3(signature = (sheet, ref_a1=None, max_rows=30, max_cols=15))]
    fn preview_grid<'py>(&self, py: Python<'py>, sheet: &str, ref_a1: Option<&str>, max_rows: u32, max_cols: u32) -> PyResult<Bound<'py, PyDict>> {
        let g = self.inner.preview_grid(sheet, ref_a1, max_rows, max_cols).map_err(to_py_err)?;
        let d = PyDict::new(py);
        d.set_item("sheet", g.sheet)?;
        d.set_item("target_ref", g.target_ref)?;
        d.set_item("total_rows", g.total_rows)?;
        d.set_item("total_cols", g.total_cols)?;
        d.set_item("truncated", g.truncated)?;
        let rows = PyList::empty(py);
        for r in g.rows {
            let row = PyList::empty(py);
            for (a1, val, f) in r {
                let cd = PyDict::new(py);
                cd.set_item("ref", a1)?;
                cd.set_item("value", cell_value_to_py(py, &val)?)?;
                cd.set_item("formula", f)?;
                row.append(cd)?;
            }
            rows.append(row)?;
        }
        d.set_item("rows", rows)?;
        Ok(d)
    }

    fn tables<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyList>> {
        let metas = self.inner.tables().map_err(to_py_err)?;
        let out = PyList::empty(py);
        for m in metas {
            let d = PyDict::new(py);
            d.set_item("name", m.name)?;
            d.set_item("display_name", m.display_name)?;
            d.set_item("sheet", m.sheet_name)?;
            d.set_item("ref", m.range.to_a1())?;
            let calc_cols = PyDict::new(py);
            for (col, f) in m.columns.iter().zip(m.column_formulas.iter()) { if let Some(formula) = f { calc_cols.set_item(col, formula)?; } }
            d.set_item("columns", m.columns)?;
            d.set_item("calculated_columns", calc_cols)?;
            d.set_item("header_row_count", m.header_row_count)?;
            d.set_item("totals_row_count", m.totals_row_count)?;
            out.append(d)?;
        }
        Ok(out)
    }

    fn table_rows<'py>(&self, py: Python<'py>, table_name: &str) -> PyResult<Bound<'py, PyList>> {
        let rows = self.inner.table_rows(table_name).map_err(to_py_err)?;
        rows_to_py(py, rows)
    }

    fn table_where<'py>(&self, py: Python<'py>, table_name: &str, filters: &Bound<'py, PyDict>) -> PyResult<Bound<'py, PyList>> {
        let parsed = parse_filters(filters)?;
        let rows = self.inner.table_where(table_name, &parsed).map_err(to_py_err)?;
        rows_to_py(py, rows)
    }

    fn table_get<'py>(&self, py: Python<'py>, table_name: &str, filters: &Bound<'py, PyDict>) -> PyResult<Bound<'py, PyDict>> {
        let parsed = parse_filters(filters)?;
        let row = self.inner.table_get(table_name, &parsed).map_err(to_py_err)?;
        row_to_py(py, row)
    }

    fn table_get_cell<'py>(&self, py: Python<'py>, table_name: &str, excel_row: u32, col_name: &str) -> PyResult<PyObject> {
        let info = self.inner.table_get_cell(table_name, excel_row, col_name).map_err(|e| match e {
            OxlError::NotFound(m) => PyKeyError::new_err(m), other => to_py_err(other)
        })?;
        cell_value_to_py(py, &info.value)
    }

    fn table_get_row<'py>(&self, py: Python<'py>, table_name: &str, excel_row: u32) -> PyResult<Bound<'py, PyDict>> {
        let row = self.inner.table_get_row(table_name, excel_row).map_err(to_py_err)?;
        let vals = PyDict::new(py);
        for (k, v) in &row.values { vals.set_item(k, cell_value_to_py(py, v)?)?; }
        Ok(vals)
    }

    fn table_set_cell(&self, table_name: &str, excel_row: u32, col_name: &str, value: &Bound<'_, PyAny>) -> PyResult<()> {
        let cv = py_to_cell_value(value)?;
        self.inner.table_set_cell(table_name, excel_row, col_name, cv).map_err(|e| match e {
            OxlError::NotFound(m) => PyKeyError::new_err(m), other => to_py_err(other)
        })
    }

    fn table_append(&self, table_name: &str, rows: &Bound<'_, PyList>) -> PyResult<String> {
        let mut parsed_rows = Vec::with_capacity(rows.len());
        for item in rows.iter() {
            let dict = item.downcast::<PyDict>()?;
            let mut map = HashMap::new();
            for (k, v) in dict.iter() {
                let col: String = k.extract()?;
                let val = py_to_cell_value(&v)?;
                map.insert(col, val);
            }
            parsed_rows.push(map);
        }
        let new_range = self.inner.table_append(table_name, parsed_rows).map_err(to_py_err)?;
        Ok(new_range.to_a1())
    }

    fn sheet_xml(&self, sheet: &str) -> PyResult<String> { self.inner.sheet_xml(sheet).map_err(to_py_err) }

    #[pyo3(signature = (sheet, xml_fragment, index=None))]
    fn sheet_attach_xml(&self, sheet: &str, xml_fragment: &str, index: Option<usize>) -> PyResult<()> {
        self.inner.sheet_attach_xml(sheet, xml_fragment, index).map_err(to_py_err)
    }

    fn diff<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyDict>> {
        let report = self.inner.diff();
        let d = PyDict::new(py);
        d.set_item("dirty_parts", report.dirty_parts)?;
        d.set_item("removed_parts", report.removed_parts)?;
        d.set_item("needs_recalc", report.needs_recalc)?;

        let cells = PyList::empty(py);
        for c in report.cell_changes {
            let cd = PyDict::new(py);
            cd.set_item("sheet", c.sheet)?;
            cd.set_item("ref", c.cell_ref)?;
            cd.set_item("kind", c.kind)?;
            cd.set_item("old", c.old_value)?;
            cd.set_item("new", c.new_value)?;
            cells.append(cd)?;
        }
        d.set_item("cells", cells)?;

        let tables = PyList::empty(py);
        for t in report.table_changes {
            let td = PyDict::new(py);
            td.set_item("table", t.table)?;
            td.set_item("sheet", t.sheet)?;
            td.set_item("old_ref", t.old_ref)?;
            td.set_item("new_ref", t.new_ref)?;
            td.set_item("rows_added", t.rows_added)?;
            tables.append(td)?;
        }
        d.set_item("tables", tables)?;
        Ok(d)
    }

    fn validate<'py>(&self, py: Python<'py>) -> PyResult<Bound<'py, PyDict>> {
        let report = self.inner.validate();
        let d = PyDict::new(py);
        d.set_item("valid", report.is_valid())?;
        d.set_item("errors", report.errors)?;
        d.set_item("checked_parts", report.checked_parts)?;
        d.set_item("unchecked_notes", report.unchecked_notes)?;
        Ok(d)
    }
}

fn trace_to_py<'py>(py: Python<'py>, node: &oxl::TraceNode) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("sheet", &node.sheet)?;
    d.set_item("ref", &node.cell_ref)?;
    d.set_item("value", &node.value)?;
    d.set_item("formula", &node.formula)?;
    d.set_item("truncated", node.truncated)?;
    let preds = PyList::empty(py);
    for p in &node.precedents { preds.append(trace_to_py(py, p)?)?; }
    d.set_item("precedents", preds)?;
    Ok(d)
}

fn audit_cells_to_py<'py>(py: Python<'py>, items: &[oxl::AuditCell]) -> PyResult<Bound<'py, PyList>> {
    let out = PyList::empty(py);
    for it in items {
        let d = PyDict::new(py);
        d.set_item("sheet", &it.sheet)?;
        d.set_item("ref", &it.cell_ref)?;
        d.set_item("formula", &it.formula)?;
        d.set_item("detail", &it.detail)?;
        out.append(d)?;
    }
    Ok(out)
}

fn rows_vals_refs_to_py<'py>(py: Python<'py>, items: impl IntoIterator<Item = (Option<u32>, Vec<CellValue>, Vec<String>)>) -> PyResult<Bound<'py, PyList>> {
    let rows = PyList::empty(py);
    for (row, values, refs) in items {
        let rd = PyDict::new(py);
        rd.set_item("row", row)?;
        let vals = PyList::empty(py);
        for v in &values { vals.append(cell_value_to_py(py, v)?)?; }
        rd.set_item("values", vals)?;
        rd.set_item("refs", refs)?;
        rows.append(rd)?;
    }
    Ok(rows)
}

fn parse_filters(filters: &Bound<'_, PyDict>) -> PyResult<Vec<(String, CellValue)>> {
    let mut out = Vec::with_capacity(filters.len());
    for (k, v) in filters.iter() { out.push((k.extract::<String>()?, py_to_cell_value(&v)?)); }
    Ok(out)
}

fn row_to_py<'py>(py: Python<'py>, row: oxl::workbook::TableRowData) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("row", row.excel_row)?;
    let vals = PyDict::new(py);
    for (k, v) in &row.values { vals.set_item(k, cell_value_to_py(py, v)?)?; }
    d.set_item("values", vals)?;
    Ok(d)
}

fn rows_to_py<'py>(py: Python<'py>, rows: Vec<oxl::workbook::TableRowData>) -> PyResult<Bound<'py, PyList>> {
    let out = PyList::empty(py);
    for row in rows { out.append(row_to_py(py, row)?)?; }
    Ok(out)
}

#[pyfunction]
fn compare<'py>(py: Python<'py>, before: &PyWorkbook, after: &PyWorkbook) -> PyResult<Bound<'py, PyDict>> {
    let report = oxl::compare(&before.inner, &after.inner).map_err(to_py_err)?;
    let d = PyDict::new(py);
    d.set_item("added_sheets", report.added_sheets)?;
    d.set_item("removed_sheets", report.removed_sheets)?;
    d.set_item("summary", report.summary)?;

    let cells = PyList::empty(py);
    for c in report.cells {
        let cd = PyDict::new(py);
        cd.set_item("sheet", c.sheet)?;
        cd.set_item("ref", c.cell_ref)?;
        cd.set_item("kind", c.kind)?;
        cd.set_item("old_value", c.old_value)?;
        cd.set_item("new_value", c.new_value)?;
        cd.set_item("old_formula", c.old_formula)?;
        cd.set_item("new_formula", c.new_formula)?;
        cd.set_item("delta", c.delta)?;
        cd.set_item("role", c.role)?;
        cells.append(cd)?;
    }
    d.set_item("cells", cells)?;

    let tables = PyList::empty(py);
    for t in report.tables {
        let td = PyDict::new(py);
        td.set_item("table", t.table)?;
        td.set_item("sheet", t.sheet)?;
        td.set_item("kind", t.kind)?;
        td.set_item("old_ref", t.old_ref)?;
        td.set_item("new_ref", t.new_ref)?;
        tables.append(td)?;
    }
    d.set_item("tables", tables)?;
    Ok(d)
}

#[pymodule]
pub fn _native(py: Python<'_>, m: &Bound<'_, PyModule>) -> PyResult<()> {
    m.add("__version__", env!("CARGO_PKG_VERSION"))?;
    m.add_class::<PyWorkbook>()?;
    m.add_function(wrap_pyfunction!(compare, m)?)?;
    m.add("OxlError", py.get_type::<PyOxlError>())?;
    m.add("NotFoundError", py.get_type::<PyNotFoundError>())?;
    m.add("DuplicateKeyError", py.get_type::<PyDuplicateKeyError>())?;
    m.add("UnsupportedError", py.get_type::<PyUnsupportedError>())?;
    Ok(())
}

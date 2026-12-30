use oxl::{CellValue, OxlError, RangeCellInput, Workbook};
use std::collections::HashMap;
use std::io::{Cursor, Read, Write};
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

const UNTOUCHED_CHART_XML: &[u8] =
    br#"<?xml version="1.0" encoding="UTF-8"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><!-- keep exact formatting & comments --><c:roundedCorners val="0"/></c:chartSpace>"#;

/// Build a realistic `.xlsx` in memory with:
/// - Sheets `Aufträge` and `Archiv`
/// - `Aufträge!B2` and `Archiv!G19` sharing `sharedStrings[0]` ("Offen"), plus `sharedStrings[1]` ("Bezahlt")
/// - `xl/styles.xml` with custom German date format (`dd.mm.yyyy`, style index 16) and datetime (`dd.mm.yyyy hh:mm`, style index 17)
/// - Styled cells (`s="10"`, `s="14"`, `s="15"`)
/// - Excel Table `Aufträge` (`A1:D3`) with `autoFilter` and `<calculatedColumnFormula>[@Netto]*1.19</calculatedColumnFormula>` on `Brutto`
/// - Formula cell `Aufträge!D2` (`=[@Netto]*1.19`, cached `119`) + `xl/calcChain.xml`
/// - An untouched chart XML payload (`xl/charts/chart1.xml`)
fn build_fixture_xlsx() -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

    let mut cell_xfs = String::new();
    // indices 0..=15: standard styles (numFmtId=0)
    for _ in 0..=15 { cell_xfs.push_str(r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#); }
    // index 16: custom date format (numFmtId=164 -> dd.mm.yyyy)
    cell_xfs.push_str(r#"<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#);
    // index 17: custom datetime format (numFmtId=165 -> dd.mm.yyyy hh:mm)
    cell_xfs.push_str(r#"<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>"#);

    let styles_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="dd.mm.yyyy"/>
    <numFmt numFmtId="165" formatCode="dd.mm.yyyy hh:mm"/>
  </numFmts>
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="18">{cell_xfs}</cellXfs>
</styleSheet>"#
    );

    let files: Vec<(&str, Vec<u8>)> = vec![
        (
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
  <Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>"#
                .to_vec(),
        ), (
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#
                .to_vec(),
        ), (
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#
                .to_vec(),
        ), (
            "xl/workbook.xml",
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Aufträge" sheetId="1" r:id="rId1"/>
    <sheet name="Archiv" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#
                .as_bytes()
                .to_vec(),
        ), ("xl/styles.xml", styles_xml.into_bytes()), (
            "xl/sharedStrings.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="6" uniqueCount="6">
  <si><t>Offen</t></si>
  <si><t>Bezahlt</t></si>
  <si><t>Auftragsnummer</t></si>
  <si><t>Status</t></si>
  <si><t>Netto</t></si>
  <si><t>Brutto</t></si>
</sst>"#
                .to_vec(),
        ), (
            "xl/worksheets/_rels/sheet1.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"#
                .to_vec(),
        ), (
            "xl/worksheets/sheet1.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:F3"/>
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>2</v></c>
      <c r="B1" t="s"><v>3</v></c>
      <c r="C1" t="s"><v>4</v></c>
      <c r="D1" t="s"><v>5</v></c>
    </row>
    <row r="2">
      <c r="A2" s="10"><v>4711</v></c>
      <c r="B2" s="14" t="s"><v>0</v></c>
      <c r="C2" s="15"><v>100</v></c>
      <c r="D2" s="15"><f>[@Netto]*1.19</f><v>119</v></c>
      <c r="E2" s="16"><v>45658</v></c>
      <c r="F2" s="17"><v>45658.5</v></c>
    </row>
    <row r="3">
      <c r="A3" s="10"><v>4712</v></c>
      <c r="B3" s="14" t="s"><v>0</v></c>
      <c r="C3" s="15"><v>200</v></c>
      <c r="D3" s="15"><f>[@Netto]*1.19</f><v>238</v></c>
    </row>
  </sheetData>
  <tableParts count="1">
    <tablePart r:id="rId1"/>
  </tableParts>
</worksheet>"#
                .to_vec(),
        ), (
            "xl/worksheets/sheet2.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="G19"/>
  <sheetData>
    <row r="19">
      <c r="G19" t="s"><v>0</v></c>
    </row>
  </sheetData>
</worksheet>"#
                .to_vec(),
        ), (
            "xl/tables/table1.xml",
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Aufträge" displayName="Aufträge" ref="A1:D3" headerRowCount="1" totalsRowCount="0">
  <autoFilter ref="A1:D3"/>
  <tableColumns count="4">
    <tableColumn id="1" name="Auftragsnummer"/>
    <tableColumn id="2" name="Status"/>
    <tableColumn id="3" name="Netto"/>
    <tableColumn id="4" name="Brutto">
      <calculatedColumnFormula>[@Netto]*1.19</calculatedColumnFormula>
    </tableColumn>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"#
                .as_bytes()
                .to_vec(),
        ), (
            "xl/calcChain.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="D2" i="1"/></calcChain>"#
                .to_vec(),
        ), ("xl/charts/chart1.xml", UNTOUCHED_CHART_XML.to_vec()),
    ];

    for (name, content) in files {
        writer.start_file(name, opts).unwrap();
        writer.write_all(&content).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

#[test]
fn noop_save_is_byte_identical() {
    let original = build_fixture_xlsx();
    let wb = Workbook::from_bytes(original.clone()).unwrap();
    assert_eq!(wb.sheet_names(), vec!["Aufträge", "Archiv"]);
    let saved = wb.to_bytes().unwrap();
    assert_eq!(saved, original, "untouched save must return exact original bytes");
}

#[test]
fn shared_string_cow_isolates_sheets_and_preserves_untouched_parts() {
    let original = build_fixture_xlsx();
    let wb = Workbook::from_bytes(original).unwrap();

    assert_eq!(wb.get_cell("Aufträge", "B2").unwrap().value, CellValue::Text("Offen".into()));
    assert_eq!(wb.get_cell("Archiv", "G19").unwrap().value, CellValue::Text("Offen".into()));

    wb.set_cell_value("Aufträge", "B2", CellValue::Text("Bezahlt".into())).unwrap();

    let b2 = wb.get_cell("Aufträge", "B2").unwrap();
    assert_eq!(b2.value, CellValue::Text("Bezahlt".into()));
    assert_eq!(b2.style_index, Some(14));

    let diff = wb.diff();
    assert!(!diff.dirty_parts.contains(&"xl/sharedStrings.xml".to_string()));
    assert!(!diff.dirty_parts.contains(&"xl/worksheets/sheet2.xml".to_string()));
    assert!(!diff.dirty_parts.contains(&"xl/charts/chart1.xml".to_string()));

    let saved = wb.to_bytes().unwrap();
    let reopened = Workbook::from_bytes(saved.clone()).unwrap();
    assert_eq!(reopened.get_cell("Aufträge", "B2").unwrap().value, CellValue::Text("Bezahlt".into()));
    assert_eq!(reopened.get_cell("Archiv", "G19").unwrap().value, CellValue::Text("Offen".into()));

    let mut archive = ZipArchive::new(Cursor::new(&saved)).unwrap();
    let mut chart_bytes = Vec::new();
    archive.by_name("xl/charts/chart1.xml").unwrap().read_to_end(&mut chart_bytes).unwrap();
    assert_eq!(chart_bytes, UNTOUCHED_CHART_XML);
}

#[test]
fn calculated_column_formula_and_table_recalculate() {
    let wb = Workbook::from_bytes(build_fixture_xlsx()).unwrap();

    // Append row WITHOUT specifying `Brutto` -> must inherit `[@Netto]*1.19`!
    let mut new_row = HashMap::new();
    new_row.insert("Auftragsnummer".into(), CellValue::Number(4713.0));
    new_row.insert("Status".into(), CellValue::Text("Bezahlt".into()));
    new_row.insert("Netto".into(), CellValue::Number(300.0));

    let new_range = wb.table_append("Aufträge", vec![new_row]).unwrap();
    assert_eq!(new_range.to_a1(), "A1:D4");

    let d4_before = wb.get_cell("Aufträge", "D4").unwrap();
    assert_eq!(d4_before.formula.as_deref(), Some("[@Netto]*1.19"));
    assert_eq!(d4_before.style_index, Some(15));
    assert!(d4_before.stale);

    // Recalculate in-process -> D4 becomes 357 and stale flips to false!
    let report = wb.recalculate().unwrap();
    assert_eq!(report.evaluated, 3);
    assert!(report.unsupported.is_empty());
    assert!(report.errors.is_empty());
    assert!(report.cycles.is_empty());

    let d4_after = wb.get_cell("Aufträge", "D4").unwrap();
    assert_eq!(d4_after.value, CellValue::Number(357.0));
    assert!(!d4_after.stale);
    assert!(wb.validate().is_valid());
}

#[test]
fn calc_engine_sum_if_sumifs_errors_cycles_and_unsupported() {
    let wb = Workbook::new().unwrap();

    // Block range write into A1:C4
    wb.set_range("Sheet1", "A1:C4", vec![
        vec![
            RangeCellInput::Value(CellValue::Text("Kategorie".into())), RangeCellInput::Value(CellValue::Text("Status".into())),
            RangeCellInput::Value(CellValue::Text("Betrag".into())),
        ], vec![
            RangeCellInput::Value(CellValue::Text("A".into())), RangeCellInput::Value(CellValue::Text("Offen".into())),
            RangeCellInput::Value(CellValue::Number(100.0)),
        ], vec![
            RangeCellInput::Value(CellValue::Text("A".into())), RangeCellInput::Value(CellValue::Text("Bezahlt".into())),
            RangeCellInput::Value(CellValue::Number(250.0)),
        ], vec![
            RangeCellInput::Value(CellValue::Text("B".into())), RangeCellInput::Value(CellValue::Text("Offen".into())),
            RangeCellInput::Value(CellValue::Number(400.0)),
        ],
    ]).unwrap();

    // Arithmetic + SUM + IF + SUMIFS
    wb.set_cell_formula("Sheet1", "E1", "=SUM(C2:C4)*1.19").unwrap();
    wb.set_cell_formula("Sheet1", "E2", r#"=SUMIFS(C2:C4, A2:A4, "A", B2:B4, "Bezahlt")"#).unwrap();
    wb.set_cell_formula("Sheet1", "E3", r#"=IF(E2>200, "Hoch", "Niedrig")"#).unwrap();

    // Error propagation & IFERROR recovery
    wb.set_cell_formula("Sheet1", "F1", "=10/0").unwrap();
    wb.set_cell_formula("Sheet1", "F2", "=F1+5").unwrap();
    wb.set_cell_formula("Sheet1", "F3", "=IFERROR(F1, 99)").unwrap();

    // Circular reference (G1 <-> G2)
    wb.set_cell_formula("Sheet1", "G1", "=G2+1").unwrap();
    wb.set_cell_formula("Sheet1", "G2", "=G1+1").unwrap();

    // Unsupported function propagation (H1 -> H2)
    wb.set_cell_formula("Sheet1", "H1", "=BESSELJ(C2, 1)").unwrap();
    wb.set_cell_formula("Sheet1", "H2", "=H1*2").unwrap();

    let report = wb.recalculate().unwrap();
    assert_eq!(report.evaluated, 6);
    assert_eq!(report.errors.len(), 2); // F1, F2 (#DIV/0!)
    assert_eq!(report.cycles.len(), 2); // G1, G2
    assert_eq!(report.unsupported.len(), 2); // H1, H2

    assert_eq!(wb.get_cell("Sheet1", "E1").unwrap().value, CellValue::Number(892.5));
    assert_eq!(wb.get_cell("Sheet1", "E2").unwrap().value, CellValue::Number(250.0));
    assert_eq!(wb.get_cell("Sheet1", "E3").unwrap().value, CellValue::Text("Hoch".into()));
    assert!(!wb.get_cell("Sheet1", "E3").unwrap().stale);

    assert_eq!(wb.get_cell("Sheet1", "F1").unwrap().value, CellValue::Error("#DIV/0!".into()));
    assert_eq!(wb.get_cell("Sheet1", "F2").unwrap().value, CellValue::Error("#DIV/0!".into()));
    assert_eq!(wb.get_cell("Sheet1", "F3").unwrap().value, CellValue::Number(99.0));

    // Cycle & unsupported cells honestly stay stale!
    assert!(wb.get_cell("Sheet1", "G1").unwrap().stale);
    assert!(wb.get_cell("Sheet1", "H1").unwrap().stale);
    assert!(wb.get_cell("Sheet1", "H2").unwrap().stale);

    // Dependency analysis
    let deps = wb.dependents("Sheet1", "C3").unwrap();
    assert!(deps.contains(&("Sheet1".into(), "E1".into())));
    assert!(deps.contains(&("Sheet1".into(), "E2".into())));
    assert!(deps.contains(&("Sheet1".into(), "E3".into())));
}

#[test]
fn styles_date_and_datetime_detection_and_roundtrip() {
    let wb = Workbook::from_bytes(build_fixture_xlsx()).unwrap();

    // E2 has custom `dd.mm.yyyy` (serial 45658 -> 2025-01-01)
    assert_eq!(wb.get_cell("Aufträge", "E2").unwrap().value, CellValue::Date { year: 2025, month: 1, day: 1 });
    // F2 has custom `dd.mm.yyyy hh:mm` (serial 45658.5 -> 2025-01-01 12:00:00)
    assert_eq!(wb.get_cell("Aufträge", "F2").unwrap().value, CellValue::DateTime { year: 2025, month: 1, day: 1, hour: 12, minute: 0, second: 0 });

    // Writing a new date into an unstyled cell creates/applies a built-in date style
    let blank = Workbook::new().unwrap();
    blank.set_cell_value("Sheet1", "A1", CellValue::Date { year: 2026, month: 12, day: 2 }).unwrap();
    let reopened = Workbook::from_bytes(blank.to_bytes().unwrap()).unwrap();
    assert_eq!(reopened.get_cell("Sheet1", "A1").unwrap().value, CellValue::Date { year: 2026, month: 12, day: 2 });
    assert!(reopened.validate().is_valid());
}

#[test]
fn compiled_sdk_schema_detects_missing_required_attr_and_bad_order() {
    let wb = Workbook::new().unwrap();
    // Inject a `<dimension/>` missing required `ref` attribute at explicit index 0
    wb.sheet_attach_xml("Sheet1", "<dimension/>", Some(0)).unwrap();
    let report = wb.validate();
    assert!(!report.is_valid());
    assert!(report.errors.iter().any(|e| e.contains("<dimension>") && e.contains("ref")), "expected missing required attr error, got: {:?}", report.errors);
}

#[test]
fn duplicate_key_error_is_raised() {
    let wb = Workbook::from_bytes(build_fixture_xlsx()).unwrap();
    let dup = wb.table_get("Aufträge", &[("Status".into(), CellValue::Text("Offen".into()))]);
    assert!(matches!(dup, Err(OxlError::DuplicateKey(_))));
}

fn build_shared_formula_and_names_xlsx() -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let opts = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let files: &[(&str, &[u8])] = &[
        (
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
        ),
        (
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
        ),
        (
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Daten" sheetId="1" r:id="rId1"/>
  </sheets>
  <definedNames>
    <definedName name="MwSt">1.19</definedName>
    <definedName name="Mengen">Daten!$B$2:$B$4</definedName>
  </definedNames>
</workbook>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>SKU</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Menge</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Preis</t></is></c>
      <c r="D1" t="inlineStr"><is><t>Brutto</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>P-1</t></is></c>
      <c r="B2"><v>2</v></c>
      <c r="C2"><v>50</v></c>
      <c r="D2"><f t="shared" ref="D2:D4" si="0">B2*C2*MwSt</f><v>0</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>P-2</t></is></c>
      <c r="B3"><v>3</v></c>
      <c r="C3"><v>100</v></c>
      <c r="D3"><f t="shared" si="0"/><v>0</v></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>P-3</t></is></c>
      <c r="B4"><v>5</v></c>
      <c r="C4"><v>20</v></c>
      <c r="D4"><f t="shared" si="0"/><v>0</v></c>
    </row>
  </sheetData>
</worksheet>"#,
        ),
    ];
    for (name, content) in files {
        writer.start_file(*name, opts).unwrap();
        writer.write_all(content).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

#[test]
fn shared_formulas_defined_names_whole_columns_and_new_functions() {
    let wb = Workbook::from_bytes(build_shared_formula_and_names_xlsx()).unwrap();

    // Shared formula follower cells expand their shifted formulas automatically!
    assert_eq!(wb.get_cell("Daten", "D3").unwrap().formula.as_deref(), Some("B3*C3*MwSt"));
    assert_eq!(wb.get_cell("Daten", "D4").unwrap().formula.as_deref(), Some("B4*C4*MwSt"));
    assert_eq!(wb.sheet_dimension("Daten").unwrap().as_deref(), Some("A1:D4"));

    // Whole-column refs, Defined Names, SUMPRODUCT, XLOOKUP, IFNA
    wb.set_cell_formula("Daten", "F1", "=SUM(D:D)").unwrap();
    wb.set_cell_formula("Daten", "F2", "=SUMPRODUCT(Mengen, C2:C4)").unwrap();
    wb.set_cell_formula("Daten", "F3", r#"=XLOOKUP("P-2", A:A, D:D, -1)"#).unwrap();
    wb.set_cell_formula("Daten", "F4", r#"=IFNA(XLOOKUP("MISSING", A:A, D:D), 999)"#).unwrap();
    wb.set_cell_formula("Daten", "F5", "=IFNA(1/0, 999)").unwrap();

    let report = wb.recalculate().unwrap();
    assert_eq!(report.evaluated, 8);
    assert_eq!(report.errors.len(), 1); // F5 (#DIV/0! passes through IFNA!)
    assert!(report.unsupported.is_empty());

    assert_eq!(wb.get_cell("Daten", "D2").unwrap().value, CellValue::Number(119.0));
    assert_eq!(wb.get_cell("Daten", "D3").unwrap().value, CellValue::Number(357.0));
    assert_eq!(wb.get_cell("Daten", "D4").unwrap().value, CellValue::Number(119.0));
    assert_eq!(wb.get_cell("Daten", "F1").unwrap().value, CellValue::Number(595.0));
    assert_eq!(wb.get_cell("Daten", "F2").unwrap().value, CellValue::Number(500.0));
    assert_eq!(wb.get_cell("Daten", "F3").unwrap().value, CellValue::Number(357.0));
    assert_eq!(wb.get_cell("Daten", "F4").unwrap().value, CellValue::Number(999.0));
    assert_eq!(wb.get_cell("Daten", "F5").unwrap().value, CellValue::Error("#DIV/0!".into()));

    // Overwriting shared-formula master D2 must materialize D3 & D4 so they survive save/reopen!
    wb.set_cell_value("Daten", "D2", CellValue::Number(42.0)).unwrap();
    let reopened = Workbook::from_bytes(wb.to_bytes().unwrap()).unwrap();
    assert_eq!(reopened.get_cell("Daten", "D2").unwrap().value, CellValue::Number(42.0));
    assert_eq!(reopened.get_cell("Daten", "D3").unwrap().formula.as_deref(), Some("B3*C3*MwSt"));
    assert_eq!(reopened.get_cell("Daten", "D4").unwrap().formula.as_deref(), Some("B4*C4*MwSt"));
    reopened.recalculate().unwrap();
    assert_eq!(reopened.get_cell("Daten", "D3").unwrap().value, CellValue::Number(357.0));
}

#[test]
fn table_append_rejects_collision_with_occupied_cell_below() {
    let wb = Workbook::from_bytes(build_fixture_xlsx()).unwrap();
    // Place an occupied summary cell directly below table Aufträge (A1:D3 -> A4)
    wb.set_cell_value("Aufträge", "A4", CellValue::Text("Gesamt".into())).unwrap();

    let mut row = HashMap::new();
    row.insert("Auftragsnummer".into(), CellValue::Number(4799.0));
    row.insert("Status".into(), CellValue::Text("Offen".into()));
    row.insert("Netto".into(), CellValue::Number(10.0));

    let err = wb.table_append("Aufträge", vec![row]).unwrap_err();
    assert!(matches!(err, OxlError::Validation(_)), "expected Validation error, got {err:?}");
    // Table ref must remain untouched after rejected preflight!
    assert_eq!(wb.table_meta("Aufträge").unwrap().range.to_a1(), "A1:D3");
    assert_eq!(wb.get_cell("Aufträge", "A4").unwrap().value, CellValue::Text("Gesamt".into()));
}

#[test]
fn roundtrips_a1_coords() {
    for (a1, row, col) in [("A1", 1, 1), ("Z10", 10, 26), ("AA1", 1, 27), ("AZ5", 5, 52), ("XFD1048576", 1_048_576, 16_384)] {
        let parsed = oxl::CellRef::parse(a1).unwrap();
        assert_eq!(parsed, oxl::CellRef { row, col });
        assert_eq!(parsed.to_a1(), a1);
    }
    assert_eq!(oxl::CellRef::parse("$B$2").unwrap(), oxl::CellRef { row: 2, col: 2 });
}

#[test]
fn converts_known_excel_serials() {
    use oxl::date::{serial_to_ymdhms, ymdhms_to_serial};
    // 2025-01-01 is Excel serial 45658 in the 1900 system.
    assert_eq!(serial_to_ymdhms(45658.0, false), Some((2025, 1, 1, 0, 0, 0)));
    assert_eq!(ymdhms_to_serial(2025, 1, 1, 0, 0, 0, false), 45658.0);

    // 2026-12-02 12:30:00
    let s = ymdhms_to_serial(2026, 12, 2, 12, 30, 0, false);
    assert_eq!(serial_to_ymdhms(s, false), Some((2026, 12, 2, 12, 30, 0)));

    // Pre-bug date: 1900-01-01 == 1, 1900-03-01 == 61
    assert_eq!(serial_to_ymdhms(1.0, false), Some((1900, 1, 1, 0, 0, 0)));
    assert_eq!(serial_to_ymdhms(61.0, false), Some((1900, 3, 1, 0, 0, 0)));

    // 1904 date system: 1904-01-01 == 0
    assert_eq!(serial_to_ymdhms(0.0, true), Some((1904, 1, 1, 0, 0, 0)));
}

#[test]
fn classifies_custom_date_formats() {
    use oxl::date::{DateFormatKind, classify_format_code};
    assert_eq!(classify_format_code("dd.mm.yyyy"), Some(DateFormatKind::DateOnly));
    assert_eq!(classify_format_code("[$-407]dd.mm.yyyy hh:mm"), Some(DateFormatKind::DateTime));
    assert_eq!(classify_format_code(r#"#,##0.00 "EUR""#), None);
    assert_eq!(classify_format_code(r#"0.00 "days""#), None);
}

fn num_val(wb: &Workbook, sheet: &str, a1: &str) -> f64 {
    match wb.get_cell(sheet, a1).unwrap().value { CellValue::Number(n) => n, other => panic!("{sheet}!{a1}: expected number, got {other:?}") }
}

fn assert_close(actual: f64, expected: f64, tol: f64) {
    assert!((actual - expected).abs() <= tol, "expected {expected}, got {actual} (diff {})", (actual - expected).abs());
}

#[test]
fn c1_rounding_dates_financial_lookup_conditional_arrays_and_text() {
    let wb = Workbook::new().unwrap();
    // Rounding & precision fixes
    wb.set_cell_formula("Sheet1", "A1", "=ROUND(2.675, 2)").unwrap();
    wb.set_cell_formula("Sheet1", "A2", "=ROUND(-2.675, 2)").unwrap();
    wb.set_cell_formula("Sheet1", "A3", "=ROUND(1234.5, -2)").unwrap();
    wb.set_cell_formula("Sheet1", "A4", "=ROUNDUP(3.141, 2)").unwrap();
    wb.set_cell_formula("Sheet1", "A5", "=ROUNDDOWN(-3.149, 2)").unwrap();
    wb.set_cell_formula("Sheet1", "A6", "=MROUND(10, 3)").unwrap();
    wb.set_cell_formula("Sheet1", "A7", "=TRUNC(8.987, 1)").unwrap();
    wb.set_cell_formula("Sheet1", "A8", "=CEILING(2.5, 1)").unwrap();
    wb.set_cell_formula("Sheet1", "A9", "=FLOOR(-2.5, -1)").unwrap();
    wb.set_cell_formula("Sheet1", "A10", "=CEILING.MATH(-5.5, 2, 1)").unwrap();
    wb.set_cell_formula("Sheet1", "A11", "=FLOOR.MATH(-5.5, 2, 1)").unwrap();

    // Dates & Workdays
    wb.set_cell_formula("Sheet1", "B1", "=DATE(2025, 1, 31)").unwrap();
    wb.set_cell_formula("Sheet1", "B2", "=YEAR(B1)").unwrap();
    wb.set_cell_formula("Sheet1", "B3", "=MONTH(EDATE(B1, 1))").unwrap();
    wb.set_cell_formula("Sheet1", "B4", "=DAY(EDATE(B1, 1))").unwrap();
    wb.set_cell_formula("Sheet1", "B5", "=DAY(EOMONTH(DATE(2024, 2, 10), 0))").unwrap();
    wb.set_cell_formula("Sheet1", "B6", "=DAYS(DATE(2025, 12, 31), DATE(2025, 1, 1))").unwrap();
    wb.set_cell_formula("Sheet1", "B7", "=DATE(2025, 1, 6)").unwrap(); // holiday Monday
    wb.set_cell_formula("Sheet1", "B8", "=WORKDAY(DATE(2025, 1, 3), 2, B7)").unwrap(); // Fri + 2 workdays skipping Mon -> Wed 2025-01-08
    wb.set_cell_formula("Sheet1", "B9", "=NETWORKDAYS(DATE(2025, 1, 1), DATE(2025, 1, 10), B7)").unwrap(); // 8 weekdays - 1 holiday = 7

    // Financial
    wb.set_cell_formula("Sheet1", "C1", "=PMT(0.05/12, 360, 200000)").unwrap();
    wb.set_cell_formula("Sheet1", "C2", "=PV(0.05/12, 360, C1)").unwrap();
    wb.set_cell_formula("Sheet1", "C3", "=FV(0.06, 10, -1000, -5000)").unwrap();
    wb.set_range("Sheet1", "D1:D4", vec![
        vec![RangeCellInput::Value(CellValue::Number(-1000.0))], vec![RangeCellInput::Value(CellValue::Number(300.0))],
        vec![RangeCellInput::Value(CellValue::Number(420.0))], vec![RangeCellInput::Value(CellValue::Number(680.0))],
    ]).unwrap();
    wb.set_cell_formula("Sheet1", "C4", "=NPV(0.1, D2:D4)+D1").unwrap();
    wb.set_cell_formula("Sheet1", "C5", "=IRR(D1:D4)").unwrap();
    wb.set_range("Sheet1", "E1:E4", vec![
        vec![RangeCellInput::Formula("=DATE(2025,1,1)".into())], vec![RangeCellInput::Formula("=DATE(2025,7,1)".into())],
        vec![RangeCellInput::Formula("=DATE(2026,1,1)".into())], vec![RangeCellInput::Formula("=DATE(2026,7,1)".into())],
    ]).unwrap();
    wb.set_cell_formula("Sheet1", "C6", "=XNPV(0.1, D1:D4, E1:E4)").unwrap();
    wb.set_cell_formula("Sheet1", "C7", "=XIRR(D1:D4, E1:E4)").unwrap();

    // Lookup, omitted args, broadcasting, conditional aggs, dynamic arrays, text
    wb.add_sheet("Data").unwrap();
    wb.set_range("Data", "A1:C5", vec![
        vec![
            RangeCellInput::Value(CellValue::Text("Land".into())), RangeCellInput::Value(CellValue::Text("Code".into())),
            RangeCellInput::Value(CellValue::Text("Betrag".into())),
        ], vec![
            RangeCellInput::Value(CellValue::Text("DE".into())), RangeCellInput::Value(CellValue::Text("A-10".into())),
            RangeCellInput::Value(CellValue::Number(100.0)),
        ], vec![
            RangeCellInput::Value(CellValue::Text("DE".into())), RangeCellInput::Value(CellValue::Text("A-20".into())),
            RangeCellInput::Value(CellValue::Number(250.0)),
        ], vec![
            RangeCellInput::Value(CellValue::Text("AT".into())), RangeCellInput::Value(CellValue::Text("B-10".into())),
            RangeCellInput::Value(CellValue::Number(400.0)),
        ], vec![
            RangeCellInput::Value(CellValue::Text("DE".into())), RangeCellInput::Value(CellValue::Text("A-30".into())),
            RangeCellInput::Value(CellValue::Number(50.0)),
        ],
    ]).unwrap();
    wb.set_cell_formula("Sheet1", "F1", r#"=SUMPRODUCT((Data!A2:A5="DE")*(Data!C2:C5))"#).unwrap();
    wb.set_cell_formula("Sheet1", "F2", r#"=AVERAGEIFS(Data!C2:C5, Data!A2:A5, "DE", Data!B2:B5, "A-*")"#).unwrap();
    wb.set_cell_formula("Sheet1", "F3", r#"=MINIFS(Data!C2:C5, Data!A2:A5, "DE")"#).unwrap();
    wb.set_cell_formula("Sheet1", "F4", r#"=MAXIFS(Data!C2:C5, Data!A2:A5, "DE")"#).unwrap();
    wb.set_cell_formula("Sheet1", "F5", r#"=XLOOKUP("A-2*", Data!B2:B5, Data!C2:C5, , 2)"#).unwrap();
    wb.set_cell_formula("Sheet1", "F6", r#"=XMATCH("DE", Data!A2:A5, 0, -1)"#).unwrap();
    wb.set_cell_formula("Sheet1", "F7", r#"=SUM(INDEX(Data!A2:C5, , 3))"#).unwrap();
    wb.set_cell_formula("Sheet1", "F8", r#"=SUM(FILTER(Data!C2:C5, Data!A2:A5="DE"))"#).unwrap();
    wb.set_cell_formula("Sheet1", "F9", r#"=INDEX(SORT(Data!A2:C5, 3, -1), 1, 1)"#).unwrap();
    wb.set_cell_formula("Sheet1", "F10", r#"=COUNTA(UNIQUE(Data!A2:A5))"#).unwrap();
    wb.set_cell_formula("Sheet1", "F11", r#"=NUMBERVALUE("1.234,56", ",", ".")"#).unwrap();
    wb.set_cell_formula("Sheet1", "F12", "=TEXT(1234.5, \"#,##0.00\")").unwrap();
    wb.set_cell_formula("Sheet1", "F13", r#"=TEXTJOIN("-", TRUE, "A", "", "B", "C")"#).unwrap();
    wb.set_cell_formula("Sheet1", "F14", r#"=MID(SUBSTITUTE("DE-2025-2025", "2025", "2026", 2), 9, 4)"#).unwrap();

    // SUBTOTAL (nested subtotal ignored) & AGGREGATE (ignore errors)
    wb.set_cell_formula("Data", "C6", "=SUBTOTAL(9, C2:C5)").unwrap();
    wb.set_cell_formula("Data", "C7", "=SUBTOTAL(9, C2:C6)").unwrap(); // must NOT double-count C6
    wb.set_cell_formula("Data", "D2", "=10/0").unwrap();
    wb.set_cell_value("Data", "D3", CellValue::Number(10.0)).unwrap();
    wb.set_cell_value("Data", "D4", CellValue::Number(30.0)).unwrap();
    wb.set_cell_value("Data", "D5", CellValue::Number(20.0)).unwrap();
    wb.set_cell_formula("Data", "D6", "=AGGREGATE(9, 6, D2:D5)").unwrap();
    wb.set_cell_formula("Data", "D7", "=AGGREGATE(14, 6, D2:D5, 2)").unwrap();

    let rep = wb.recalculate().unwrap();
    assert!(rep.unsupported.is_empty(), "unexpected unsupported: {:?}", rep.unsupported);
    assert_close(num_val(&wb, "Sheet1", "A1"), 2.68, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A2"), -2.68, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A3"), 1200.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A4"), 3.15, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A5"), -3.14, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A6"), 9.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A7"), 8.9, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A8"), 3.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A9"), -2.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A10"), -6.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "A11"), -4.0, 1e-12);

    assert_close(num_val(&wb, "Sheet1", "B2"), 2025.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "B3"), 2.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "B4"), 28.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "B5"), 29.0, 1e-12);
    assert_close(num_val(&wb, "Sheet1", "B6"), 364.0, 1e-12);
    assert_eq!(oxl::date::serial_to_ymdhms(num_val(&wb, "Sheet1", "B8"), false), Some((2025, 1, 8, 0, 0, 0)));
    assert_close(num_val(&wb, "Sheet1", "B9"), 7.0, 1e-12);

    assert_close(num_val(&wb, "Sheet1", "C1"), -1073.6432460242795, 1e-6);
    assert_close(num_val(&wb, "Sheet1", "C2"), 200000.0, 1e-4);
    assert_close(num_val(&wb, "Sheet1", "C3"), 22135.03344314002, 1e-4);
    assert_close(num_val(&wb, "Sheet1", "C4"), 130.72877535687447, 1e-6);
    assert_close(num_val(&wb, "Sheet1", "C5"), 0.1634056224, 1e-5);
    assert_close(num_val(&wb, "Sheet1", "C6"), 257.6131647526526, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "C7"), 0.35458439445658463, 1e-7);

    assert_close(num_val(&wb, "Sheet1", "F1"), 400.0, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "F2"), 400.0 / 3.0, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "F3"), 50.0, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "F4"), 250.0, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "F5"), 250.0, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "F6"), 4.0, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "F7"), 800.0, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "F8"), 400.0, 1e-9);
    assert_eq!(wb.get_cell("Sheet1", "F9").unwrap().value, CellValue::Text("AT".into()));
    assert_close(num_val(&wb, "Sheet1", "F10"), 2.0, 1e-9);
    assert_close(num_val(&wb, "Sheet1", "F11"), 1234.56, 1e-9);
    assert_eq!(wb.get_cell("Sheet1", "F12").unwrap().value, CellValue::Text("1,234.50".into()));
    assert_eq!(wb.get_cell("Sheet1", "F13").unwrap().value, CellValue::Text("A-B-C".into()));
    assert_eq!(wb.get_cell("Sheet1", "F14").unwrap().value, CellValue::Text("2026".into()));
    assert_close(num_val(&wb, "Data", "C6"), 800.0, 1e-9);
    assert_close(num_val(&wb, "Data", "C7"), 800.0, 1e-9);
    assert_close(num_val(&wb, "Data", "D6"), 60.0, 1e-9);
    assert_close(num_val(&wb, "Data", "D7"), 20.0, 1e-9);
}

#[test]
fn c2_audit_precedents_trace_and_enriched_compare() {
    let wb = Workbook::new().unwrap();
    wb.add_sheet("Inputs").unwrap();
    wb.set_range("Inputs", "A1:B5", vec![
        vec![RangeCellInput::Value(CellValue::Text("Qty".into())), RangeCellInput::Value(CellValue::Text("Price".into()))],
        vec![RangeCellInput::Value(CellValue::Number(2.0)), RangeCellInput::Value(CellValue::Number(10.0))],
        vec![RangeCellInput::Value(CellValue::Number(3.0)), RangeCellInput::Value(CellValue::Number(20.0))],
        vec![RangeCellInput::Value(CellValue::Number(4.0)), RangeCellInput::Value(CellValue::Number(30.0))],
        vec![RangeCellInput::Value(CellValue::Number(5.0)), RangeCellInput::Value(CellValue::Number(40.0))],
    ]).unwrap();
    wb.set_cell_formula("Inputs", "C2", "=A2*B2").unwrap();
    wb.set_cell_formula("Inputs", "C3", "=A3*B3").unwrap();
    wb.set_cell_value("Inputs", "C4", CellValue::Number(999.0)).unwrap(); // overwritten formula!
    wb.set_cell_formula("Inputs", "C5", "=A5*B5").unwrap();
    // Omitted adjacent numeric cell C5 in SUM(C2:C4), plus subtotal double-count in C7
    wb.set_cell_formula("Inputs", "C6", "=SUM(C2:C4)").unwrap();
    wb.set_cell_formula("Inputs", "C7", "=SUM(C2:C6)").unwrap();
    // Cross-sheet summary + external link + unsupported impact
    wb.set_cell_formula("Sheet1", "A1", "=Inputs!C6*1.19").unwrap();
    wb.set_cell_formula("Sheet1", "B1", "=[1]External!A1").unwrap();
    wb.set_cell_formula("Sheet1", "C1", "=BESSELJ(1, 1)").unwrap();
    wb.set_cell_formula("Sheet1", "C2", "=C1*2").unwrap();
    wb.recalculate().unwrap();

    // Mutate input without recalculating -> creates stale mismatch detected non-destructively by audit()
    let before = Workbook::from_bytes(wb.to_bytes().unwrap()).unwrap();
    wb.set_cell_value("Inputs", "A2", CellValue::Number(10.0)).unwrap();

    let preds = wb.precedents("Sheet1", "A1", true).unwrap();
    assert!(preds.contains(&("Inputs".into(), "C6".into())));
    assert!(preds.contains(&("Inputs".into(), "A2".into())));
    let tr = wb.trace("Sheet1", "A1", 4).unwrap();
    assert_eq!(tr.sheet, "Sheet1");
    assert!(!tr.precedents.is_empty());

    let audit = wb.audit().unwrap();
    assert!(audit.stale_mismatches.iter().any(|m| m.sheet == "Inputs" && m.cell_ref == "C2" && (m.delta.unwrap() - 80.0).abs() < 1e-9));
    assert!(audit.external_links.iter().any(|e| e.target.contains("[1]External!A1")));
    assert!(audit.unsupported_impacts.iter().any(|u| u.cell_ref == "C1" && u.affected_dependents.contains(&("Sheet1".into(), "C2".into()))));
    assert!(audit.formula_inconsistencies.iter().any(|f| f.sheet == "Inputs" && f.cell_ref == "C4" && f.expected_formula == "A4*B4"));
    assert!(audit.sum_checks.iter().any(|s| s.cell_ref == "C6" && s.kind == "omitted_adjacent"));
    assert!(audit.sum_checks.iter().any(|s| s.cell_ref == "C7" && s.kind == "double_counted_subtotal"));

    // After recalculation, compare() classifies input vs formula_cascade with exact delta
    wb.recalculate().unwrap();
    let cmp = oxl::compare(&before, &wb).unwrap();
    let a2 = cmp.cells.iter().find(|c| c.sheet == "Inputs" && c.cell_ref == "A2").unwrap();
    assert_eq!(a2.role, "input");
    assert_close(a2.delta.unwrap(), 8.0, 1e-9);
    let c2 = cmp.cells.iter().find(|c| c.sheet == "Inputs" && c.cell_ref == "C2").unwrap();
    assert_eq!(c2.role, "formula_cascade");
    assert_close(c2.delta.unwrap(), 80.0, 1e-9);
}

#[test]
fn c3_streaming_stats_columns_query_detect_tables_and_preview() {
    let wb = Workbook::new().unwrap();
    let mut rows = vec![vec![
        RangeCellInput::Value(CellValue::Text("Land".into())), RangeCellInput::Value(CellValue::Text("Kategorie".into())),
        RangeCellInput::Value(CellValue::Text("Betrag".into())),
    ]];
    for i in 1..=500 {
        if i == 250 {
            rows.push(vec![
                RangeCellInput::Value(CellValue::Text("Land".into())), RangeCellInput::Value(CellValue::Text("Kategorie".into())),
                RangeCellInput::Value(CellValue::Text("Betrag".into())),
            ]);
        } else {
            rows.push(vec![
                RangeCellInput::Value(CellValue::Text(if i % 2 == 0 { "DE" } else { "AT" }.into())),
                RangeCellInput::Value(CellValue::Text(if i % 3 == 0 { "Cloud" } else { "Beratung" }.into())),
                RangeCellInput::Value(CellValue::Number((i * 10) as f64)),
            ]);
        }
    }
    wb.set_range("Sheet1", &format!("A1:C{}", rows.len()), rows).unwrap();
    // Roundtrip via bytes so streaming reads directly from untouched ZIP without DOM allocation!
    let clean = Workbook::from_bytes(wb.to_bytes().unwrap()).unwrap();

    let st = clean.sheet_stats("Sheet1").unwrap();
    assert_eq!(st.rows, 501);
    assert_eq!(st.cols, 3);
    let betrag = st.columns.iter().find(|c| c.header.as_deref() == Some("Betrag")).unwrap();
    assert_eq!(betrag.numeric_count, 499);
    let expected_sum: f64 = (1..=500).filter(|&i| i != 250).map(|i| (i * 10) as f64).sum();
    assert_close(betrag.sum.unwrap(), expected_sum, 1e-6);

    let slice = clean.read_columns("Sheet1", &["Land".into(), "Betrag".into()], Some(10), Some(12)).unwrap();
    assert_eq!(slice.rows.len(), 3);
    assert_eq!(slice.rows[0].refs, vec!["Sheet1!A10", "Sheet1!C10"]);

    let q = clean.query_sheet(
            "Sheet1", oxl::QueryOptions { filters: vec![oxl::QueryFilter { column: "Land".into(), op: "=".into(), value: CellValue::Text("DE".into()) }],
                group_by: vec!["Kategorie".into()], aggs: vec![oxl::QueryAgg { column: "Betrag".into(), op: "sum".into(), alias: Some("total".into()) }],
                ..Default::default() }).unwrap();
    assert_eq!(q.columns, vec!["Kategorie", "total"]);
    assert_eq!(q.rows.len(), 2);

    let tables = clean.detect_tables("Sheet1").unwrap();
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].repeated_header_rows, vec![251]);

    let prev = clean.preview_grid("Sheet1", None, 5, 2).unwrap();
    assert!(prev.truncated);
    assert_eq!(prev.total_rows, 501);
    assert_eq!(prev.total_cols, 3);
    assert_eq!(prev.rows.len(), 5);
    assert_eq!(prev.rows[0].len(), 2);
}

#[test]
fn compare_hydrates_uncached_before_formulas_and_classifies_formula_recalc() {
    let wb = Workbook::new().unwrap();
    wb.set_cell_value("Sheet1", "A1", CellValue::Number(10.0)).unwrap();
    wb.set_cell_value("Sheet1", "A2", CellValue::Number(5.0)).unwrap();
    wb.set_cell_formula("Sheet1", "B1", "=A1*2").unwrap(); // uncached <v>
    wb.set_cell_formula("Sheet1", "B2", "=A2*3").unwrap(); // uncached <v>
    let before = Workbook::from_bytes(wb.to_bytes().unwrap()).unwrap();

    // Pure recalc of uncached formulas produces zero diffs
    wb.recalculate().unwrap();
    let pure = oxl::compare(&before, &wb).unwrap();
    assert!(pure.cells.is_empty(), "expected no diffs from cache hydration, got {:?}", pure.cells);

    // Mutating A1 reports A1 (input) and B1 (formula_cascade with exact delta), never untouched B2
    wb.set_cell_value("Sheet1", "A1", CellValue::Number(15.0)).unwrap();
    wb.recalculate().unwrap();
    let cmp = oxl::compare(&before, &wb).unwrap();
    assert_eq!(cmp.cells.len(), 2);
    let b1 = cmp.cells.iter().find(|c| c.cell_ref == "B1").unwrap();
    assert_eq!(b1.role, "formula_cascade");
    assert_close(b1.delta.unwrap(), 10.0, 1e-9);

    // Non-empty stale cache in `before` is preserved as a `formula_recalc` diff (not mislabelled `input`)
    let stale = Workbook::from_bytes(build_shared_formula_and_names_xlsx()).unwrap();
    let fixed = Workbook::from_bytes(build_shared_formula_and_names_xlsx()).unwrap();
    fixed.recalculate().unwrap();
    let stale_cmp = oxl::compare(&stale, &fixed).unwrap();
    assert!(!stale_cmp.cells.is_empty());
    assert!(stale_cmp.cells.iter().all(|c| c.role == "formula_recalc"));
}

#[test]
fn audit_row_inconsistencies_cycles_and_blank_divisors() {
    let wb = Workbook::new().unwrap();
    // Row-wise horizontal projection with leading label (A2) and trailing SUM (F2): D2 is overwritten
    wb.set_cell_value("Sheet1", "A1", CellValue::Text("Metric".into())).unwrap();
    for (col, v) in [("B1", 100.0), ("C1", 110.0), ("D1", 120.0), ("E1", 130.0)] { wb.set_cell_value("Sheet1", col, CellValue::Number(v)).unwrap(); }
    wb.set_cell_value("Sheet1", "A2", CellValue::Text("Projected".into())).unwrap();
    wb.set_cell_formula("Sheet1", "B2", "=B1*1.1").unwrap();
    wb.set_cell_formula("Sheet1", "C2", "=C1*1.1").unwrap();
    wb.set_cell_value("Sheet1", "D2", CellValue::Number(999.0)).unwrap();
    wb.set_cell_formula("Sheet1", "E2", "=E1*1.1").unwrap();
    wb.set_cell_formula("Sheet1", "F2", "=SUM(B2:E2)").unwrap();

    // Circular reference between H1 and H2
    wb.set_cell_formula("Sheet1", "H1", "=H2+1").unwrap();
    wb.set_cell_formula("Sheet1", "H2", "=H1+1").unwrap();

    // Blank divisor: unguarded (J1), IFERROR-masked (J2), IF-guarded (J3, should NOT flag), explicit zero (J4, should NOT flag)
    wb.set_cell_value("Sheet1", "I1", CellValue::Number(100.0)).unwrap();
    wb.set_cell_value("Sheet1", "I4", CellValue::Number(0.0)).unwrap();
    wb.set_cell_formula("Sheet1", "J1", "=I1/K1").unwrap();
    wb.set_cell_formula("Sheet1", "J2", "=IFERROR(I1/K2, 0)").unwrap();
    wb.set_cell_formula("Sheet1", "J3", "=IF(K3=0, 0, I1/K3)").unwrap();
    wb.set_cell_formula("Sheet1", "J4", "=I1/I4").unwrap();

    let audit = wb.audit().unwrap();
    assert!(audit.formula_inconsistencies.iter().any(|f| f.cell_ref == "D2" && f.expected_formula == "D1*1.1" && f.region == "B2:E2"));
    assert!(audit.cycles.iter().any(|c| c.cell_ref == "H1"));
    assert!(audit.cycles.iter().any(|c| c.cell_ref == "H2"));
    assert!(audit.blank_divisors.iter().any(|b| b.cell_ref == "J1" && b.detail.contains("K1")));
    assert!(audit.blank_divisors.iter().any(|b| b.cell_ref == "J2" && b.detail.contains("K2")));
    assert!(!audit.blank_divisors.iter().any(|b| b.cell_ref == "J3" || b.cell_ref == "J4"));
    assert!(audit.summary.contains("cycles") && audit.summary.contains("blank_divisors"));
}

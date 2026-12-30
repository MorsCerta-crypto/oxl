from __future__ import annotations

import datetime as dt, io, zipfile
from pathlib import Path

import pytest

from oxl import DuplicateKeyError, NotFoundError, OxlError, Workbook, __version__, e


def make_fixture_bytes() -> bytes:
    buf = io.BytesIO()
    cell_xfs = "".join('<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' for _ in range(16))
    cell_xfs += '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    cell_xfs += '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'

    parts = {
        "[Content_Types].xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>""",
        "_rels/.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""",
        "xl/_rels/workbook.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>""",
        "xl/workbook.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Aufträge" sheetId="1" r:id="rId1"/>
    <sheet name="Archiv" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>""",
        "xl/styles.xml": f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
</styleSheet>""",
        "xl/sharedStrings.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="6" uniqueCount="6">
  <si><t>Offen</t></si>
  <si><t>Bezahlt</t></si>
  <si><t>Auftragsnummer</t></si>
  <si><t>Status</t></si>
  <si><t>Netto</t></si>
  <si><t>Brutto</t></si>
</sst>""",
        "xl/worksheets/_rels/sheet1.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>""",
        "xl/worksheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
</worksheet>""",
        "xl/worksheets/sheet2.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="G19"/>
  <sheetData>
    <row r="19">
      <c r="G19" t="s"><v>0</v></c>
    </row>
  </sheetData>
</worksheet>""",
        "xl/tables/table1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
</table>""",
        "xl/charts/chart1.xml": '<?xml version="1.0"?><c:chartSpace><!-- untouched --></c:chartSpace>'}

    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, xml in parts.items(): zf.writestr(name, xml)
    return buf.getvalue()


def test_noop_roundtrip_is_byte_identical(tmp_path: Path) -> None:
    assert __version__
    raw = make_fixture_bytes()
    src, dst = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    src.write_bytes(raw)

    wb = Workbook.open(src)
    assert "Aufträge" in repr(wb)
    wb.save(dst)
    assert dst.read_bytes() == raw


def test_shared_string_cow_table_calculated_column_and_recalc(tmp_path: Path) -> None:
    wb = Workbook.from_bytes(make_fixture_bytes())

    tbl = wb.tables["Aufträge"]
    assert tbl.calculated_columns == {"Brutto": "[@Netto]*1.19"}

    row = tbl.get(Auftragsnummer=4711)
    assert row["Status"] == "Offen"
    row["Status"] = "Bezahlt"

    with pytest.raises(NotFoundError): tbl.get(Auftragsnummer=9999)

    # Append without Brutto -> inherits calculatedColumnFormula automatically!
    tbl.append(dict(Auftragsnummer=4713, Status="Offen", Netto=500.0))
    with pytest.raises(DuplicateKeyError): tbl.get(Status="Offen")

    d4 = wb["Aufträge"]["D4"]
    assert d4.formula == "[@Netto]*1.19"
    assert d4.stale is True

    # Recalculate writes fresh <v> caches into XML and clears stale
    calc = wb.recalculate()
    assert calc["evaluated"] == 3
    assert calc["unsupported"] == []
    assert calc["cycles"] == []
    assert wb["Aufträge"]["D4"].value == 595
    assert wb["Aufträge"]["D4"].stale is False

    # Untouched parts & Archiv!G19 remain isolated
    diff = wb.diff()
    assert "xl/worksheets/sheet2.xml" not in diff["dirty_parts"]
    assert "xl/charts/chart1.xml" not in diff["dirty_parts"]
    assert wb.validate()["valid"] is True

    out = tmp_path / "edited.xlsx"
    wb.save(out)
    wb2 = Workbook.open(out)
    assert wb2["Aufträge"]["B2"].value == "Bezahlt"
    assert wb2["Aufträge"]["B2"].style == 14
    assert wb2["Archiv"]["G19"].value == "Offen"
    assert wb2["Aufträge"]["D4"].value == 595


def test_block_range_write_and_calc_engine_features() -> None:
    wb = Workbook.new()
    sh = wb["Sheet1"]

    # Block range write with mixed values and formulas
    sh["A1:C4"] = [["Region", "Status", "Betrag"], ["Nord", "Offen", 100], ["Nord", "Bezahlt", 250], ["Süd", "Bezahlt", 400]]
    sh["E1"] = "=SUM(C2:C4)"
    sh["E2"] = '=SUMIFS(C2:C4, A2:A4, "Nord", B2:B4, "Bezahlt")'
    sh["E3"] = '=IF(E2>=250, "OK", "LOW")'
    sh["F1"] = "=1/0"
    sh["F2"] = "=F1+1"
    sh["F3"] = "=IFERROR(F1, 42)"
    sh["G1"] = "=G2+1"
    sh["G2"] = "=G1+1"
    sh["H1"] = "=BESSELJ(C2, 1)"
    sh["H2"] = "=H1+1"

    # Shape mismatch must raise ValueError cleanly
    with pytest.raises(ValueError): sh["A1:B2"] = [[1, 2, 3], [4, 5, 6]]

    report = wb.recalculate()
    assert report["evaluated"] == 6
    assert len(report["errors"]) == 2
    assert len(report["cycles"]) == 2
    assert len(report["unsupported"]) == 2

    assert sh["E1"].value == 750
    assert sh["E2"].value == 250
    assert sh["E3"].value == "OK"
    assert sh["E3"].stale is False
    assert sh["F1"].value == "#DIV/0!"
    assert sh["F2"].value == "#DIV/0!"
    assert sh["F3"].value == 42
    assert sh["G1"].stale is True
    assert sh["H1"].stale is True
    assert sh["H2"].stale is True

    # Transitive dependents of C3
    assert ("Sheet1", "E1") in sh["C3"].dependents
    assert ("Sheet1", "E2") in sh["C3"].dependents
    assert ("Sheet1", "E3") in sh["C3"].dependents


def test_styles_date_and_datetime_roundtrip() -> None:
    wb = Workbook.from_bytes(make_fixture_bytes())
    assert wb["Aufträge"]["E2"].value == dt.date(2025, 1, 1)
    assert wb["Aufträge"]["F2"].value == dt.datetime(2025, 1, 1, 12, 0, 0)

    # Write Python date & datetime into a blank workbook and roundtrip
    wb_new = Workbook.new()
    wb_new["Sheet1"]["A1"] = dt.date(2026, 12, 2)
    wb_new["Sheet1"]["A2"] = dt.datetime(2026, 12, 2, 14, 30, 0)
    wb_new["Sheet1"]["A3"] = "=A1+7"
    wb_new.recalculate()

    wb2 = Workbook.from_bytes(wb_new.to_bytes())
    assert wb2["Sheet1"]["A1"].value == dt.date(2026, 12, 2)
    assert wb2["Sheet1"]["A2"].value == dt.datetime(2026, 12, 2, 14, 30, 0)
    assert wb2["Sheet1"]["A3"].value == 46365  # 2026-12-09 serial
    assert wb2.validate()["valid"] is True


def test_xml_escape_hatch_inserts_in_schema_order() -> None:
    wb = Workbook.from_bytes(make_fixture_bytes())
    sh = wb["Aufträge"]
    sh.xml(e.autoFilter(ref="A1:D3"))
    xml = str(sh.xml)

    assert xml.index("</sheetData>") < xml.index("<autoFilter") < xml.index("<tableParts")
    assert wb.validate()["valid"] is True


def test_live_table_row_dict_filters_dimension_and_collision_guard() -> None:
    wb = Workbook.from_bytes(make_fixture_bytes())
    sh = wb["Aufträge"]
    assert sh.dimension == "A1:F3"
    assert sh.used_range is not None
    assert sh.used_range.ref == "A1:F3"
    assert Workbook.new()["Sheet1"].dimension is None
    assert Workbook.new()["Sheet1"].used_range is None

    tbl = wb.tables["Aufträge"]
    # Dict filter (supports column names with spaces/symbols)
    row = tbl.get({"Auftragsnummer": 4711})
    assert row["Brutto"] == 119

    # Live TableRow: editing Netto + recalculating updates the existing `row` handle immediately!
    row["Netto"] = 1000
    wb.recalculate()
    assert row["Brutto"] == 1190
    assert row.to_dict()["Brutto"] == 1190

    # Collision protection: placing data directly below table rejects append cleanly
    sh["A4"] = "Nicht überschreiben!"
    with pytest.raises(OxlError, match="already occupied"): tbl.append(dict(Auftragsnummer=4799, Status="Offen", Netto=50))
    assert tbl.ref == "A1:D3"
    assert sh["A4"].value == "Nicht überschreiben!"


def test_shared_formulas_defined_names_whole_columns_xlookup_sumproduct_ifna() -> None:
    parts = {
        "[Content_Types].xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>""",
        "_rels/.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""",
        "xl/_rels/workbook.xml.rels": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>""",
        "xl/workbook.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Daten" sheetId="1" r:id="rId1"/></sheets>
  <definedNames>
    <definedName name="MwSt">1.19</definedName>
    <definedName name="Mengen">Daten!$B$2:$B$4</definedName>
  </definedNames>
</workbook>""",
        "xl/worksheets/sheet1.xml": """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>SKU</t></is></c></row>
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
</worksheet>"""}

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, xml in parts.items(): zf.writestr(name, xml)

    wb = Workbook.from_bytes(buf.getvalue())
    assert wb.names == {"MwSt": "1.19", "Mengen": "Daten!$B$2:$B$4"}

    sh = wb["Daten"]
    assert sh["D3"].formula == "B3*C3*MwSt"
    assert sh["D4"].formula == "B4*C4*MwSt"

    sh["F1"] = "=SUM(D:D)"
    sh["F2"] = "=SUMPRODUCT(Mengen, C2:C4)"
    sh["F3"] = '=XLOOKUP("P-2", A:A, D:D, -1)'
    sh["F4"] = '=IFNA(XLOOKUP("NOPE", A:A, D:D), 999)'
    sh["F5"] = "=IFNA(1/0, 999)"

    report = wb.recalculate()
    assert report["evaluated"] == 8
    assert sh["D3"].value == 357
    assert sh["F1"].value == 595
    assert sh["F2"].value == 500
    assert sh["F3"].value == 357
    assert sh["F4"].value == 999
    assert sh["F5"].value == "#DIV/0!"
    assert ("Daten", "F2") in sh["B3"].dependents


def test_compare_and_sheet_ops():
    from oxl import Workbook, compare, DuplicateKeyError, OxlError
    import oxl.skill

    wb1 = Workbook.new()
    sh = wb1["Sheet1"]
    sh["A1:C2"] = [["Posten", "Netto", "Brutto"], ["Haus", 500000, "=B2*1.19"]]
    wb1.recalculate()
    orig_bytes = wb1.to_bytes()

    wb2 = Workbook.from_bytes(orig_bytes)
    wb2.rename_sheet("Sheet1", "Kalkulation")
    plan = wb2.add_sheet("Tilgung")
    plan["A1:B2"] = [["Jahr", "Rate"], [1, 2200]]
    assert wb2.sheets == ["Kalkulation", "Tilgung"]

    with pytest.raises(DuplicateKeyError): wb2.add_sheet("tilgung")
    wb2.remove_sheet("Tilgung")
    assert wb2.sheets == ["Kalkulation"]
    with pytest.raises(OxlError): wb2.remove_sheet("Kalkulation")

    wb2.rename_sheet("Kalkulation", "Sheet1")
    wb2["Sheet1"]["B2"] = 600000
    wb2["Sheet1"]["B3"] = 100
    wb2.recalculate()
    assert wb2["Sheet1"].clear("B3") == 1
    assert wb2["Sheet1"]["B3"].value is None

    wb2.add_sheet("Notizen")["A1"] = "Kunde A"
    diff = compare(orig_bytes, wb2)
    assert diff["added_sheets"] == ["Notizen"]
    assert diff["removed_sheets"] == []
    changed = {(c["sheet"], c["ref"]): c for c in diff["cells"]}
    assert changed[("Sheet1", "B2")]["kind"] == "value"
    assert changed[("Sheet1", "B2")]["old_value"] == "500000"
    assert changed[("Sheet1", "B2")]["new_value"] == "600000"
    assert changed[("Sheet1", "C2")]["kind"] == "value"
    assert changed[("Notizen", "A1")]["kind"] == "added"

    ov = wb2.overview()
    assert "Sheet1" in ov and "600000" in ov
    assert "| Row | A | B | C |" in wb2["Sheet1"].to_markdown()
    assert oxl.skill.__doc__ and "compare(before, after)" in oxl.skill.__doc__



def test_paket_c_formulas_audit_and_large_streaming():
    from oxl import compare
    wb = Workbook.new()
    sh = wb["Sheet1"]
    sh["A1:C5"] = [["Land", "Code", "Betrag"], ["DE", "A-10", 100], ["DE", "A-20", 250], ["AT", "B-10", 400], ["DE", "A-30", 50]]
    sh["E1"] = "=ROUND(2.675, 2)"
    sh["E2"] = '=SUMPRODUCT((A2:A5="DE")*(C2:C5))'
    sh["E3"] = '=XLOOKUP("A-2*", B2:B5, C2:C5, , 2)'
    sh["E4"] = '=SUM(FILTER(C2:C5, A2:A5="DE"))'
    sh["E5"] = '=NUMBERVALUE("1.234,56", ",", ".")'
    sh["E6"] = "=BESSELJ(1, 1)"
    sh["E7"] = "=E6*2"
    wb.recalculate()
    assert sh["E1"].value == 2.68
    assert sh["E2"].value == 400
    assert sh["E3"].value == 250
    assert sh["E4"].value == 400
    assert sh["E5"].value == 1234.56

    before = wb.to_bytes()
    sh["C2"] = 150
    audit = wb.audit()
    assert any(m["ref"] == "E2" and abs(m["delta"] - 50) < 1e-9 for m in audit["stale_mismatches"])
    assert any(u["ref"] == "E6" and ("Sheet1", "E7") in u["affected_dependents"] for u in audit["unsupported_impacts"])
    assert ("Sheet1", "C2") in sh["E2"].precedents
    assert sh["E2"].trace()["precedents"]

    wb.recalculate()
    diff = compare(before, wb)
    by_ref = {(c["sheet"], c["ref"]): c for c in diff["cells"]}
    assert by_ref[("Sheet1", "C2")]["role"] == "input"
    assert by_ref[("Sheet1", "C2")]["delta"] == 50
    assert by_ref[("Sheet1", "E2")]["role"] == "formula_cascade"
    assert by_ref[("Sheet1", "E2")]["delta"] == 50

    clean = Workbook.from_bytes(wb.to_bytes())
    st = clean["Sheet1"].stats()
    assert st["rows"] == 7 and st["formula_cells"] == 7
    sl = clean["Sheet1"].read_columns(["Land", "Betrag"], row_start=2, row_end=4)
    assert len(sl["rows"]) == 3 and sl["rows"][0]["refs"] == ["Sheet1!A2", "Sheet1!C2"]
    q = clean["Sheet1"].query(region="A1:C5", filters=[("Land", "=", "DE")], group_by=["Land"],
        aggs=[dict(column="Betrag", op="sum", alias="sum_de")])
    assert q["rows"][0]["values"] == ["DE", 450]
    tables = clean["Sheet1"].detect_tables()
    assert tables and tables[0]["ref"] == "A1:C5"
    md = clean["Sheet1"].to_markdown(max_rows=3, max_cols=2)
    assert "truncated preview: showing 3/7 rows, 2/5 cols" in md


def test_sheet_ergonomics_and_uncached_compare():
    import oxl
    assert oxl.skill.__doc__ and "{evaluated, unsupported, errors, cycles}" in oxl.skill.__doc__

    wb = Workbook.new()
    sh = wb["Sheet1"]
    assert sh.max_row == 0 and sh.max_col == 0
    sh["A1"] = 10
    sh["B1"] = "=A1*2"
    sh["A4"] = 5
    sh["B4"] = "=A4*3"
    before = wb.to_bytes()

    assert sh.max_row == 4 and sh.max_col == 2
    assert len(sh.cells(non_empty=True)) == 4
    prev = sh.preview(max_rows=2, max_cols=2)
    assert prev["truncated"] and prev["total_rows"] == 4 and prev["total_cols"] == 2
    md_skip = sh.to_markdown(skip_empty=True)
    assert "| 1 |" in md_skip and "| 4 |" in md_skip and "| 2 |" not in md_skip

    wb.recalculate()
    assert oxl.compare(before, wb)["cells"] == []
    sh["A1"] = 12
    wb.recalculate()
    diff = oxl.compare(before, wb)
    by_ref = {c["ref"]: c for c in diff["cells"]}
    assert set(by_ref) == {"A1", "B1"}
    assert by_ref["B1"]["role"] == "formula_cascade" and by_ref["B1"]["delta"] == 4


def test_audit_row_inconsistency_cycles_and_blank_divisors():
    wb = Workbook.new()
    sh = wb["Sheet1"]
    sh["A1:E1"] = [["Metric", 100, 110, 120, 130]]
    sh["A2:F2"] = [["Projected", "=B1*1.1", "=C1*1.1", 999, "=E1*1.1", "=SUM(B2:E2)"]]
    sh["H1"], sh["H2"] = "=H2+1", "=H1+1"
    sh["I1"], sh["I4"] = 100, 0
    sh["J1"], sh["J2"], sh["J3"], sh["J4"] = "=I1/K1", "=IFERROR(I1/K2, 0)", "=IF(K3=0, 0, I1/K3)", "=I1/I4"

    audit = wb.audit()
    assert any(f["ref"] == "D2" and f["expected_formula"] == "D1*1.1" and f["region"] == "B2:E2" for f in audit["formula_inconsistencies"])
    assert {c["ref"] for c in audit["cycles"]} == {"H1", "H2"}
    assert {b["ref"] for b in audit["blank_divisors"]} == {"J1", "J2"}
    assert "cycles" in audit["summary"] and "blank_divisors" in audit["summary"]

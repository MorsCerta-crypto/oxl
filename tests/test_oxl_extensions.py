import datetime as dt, pytest
from oxl import (Workbook, absolute_coordinate, column_index_from_string, coordinate_from_string, coordinate_to_tuple,
    describe_chart_xml, from_excel, get_column_letter, is_date_format, parse_formula, quote_sheetname,
    range_boundaries, to_excel, translate_formula, xml_parse_check)


def test_coord_and_date_helpers():
    assert get_column_letter(1) == "A"
    assert get_column_letter(27) == "AA"
    assert column_index_from_string("AA") == 27
    assert coordinate_from_string("$B$12") == ("B", 12)
    assert coordinate_to_tuple("C5") == (5, 3)
    assert range_boundaries("Sheet1!B2:D6") == (2, 2, 4, 6)
    assert absolute_coordinate("Sheet1!A1:B2") == "Sheet1!$A$1:$B$2"
    assert quote_sheetname("My Sheet") == "'My Sheet'"
    assert quote_sheetname("Model") == "Model"
    assert is_date_format("yyyy-mm-dd") is True
    assert is_date_format("$#,##0.00") is False
    d = dt.date(2025, 3, 15)
    assert from_excel(to_excel(d)) == d
    ts = dt.datetime(2025, 3, 15, 14, 30, 0)
    assert from_excel(to_excel(ts)) == ts


def test_parse_and_translate_formula():
    toks = parse_formula("=SUM(A1#)+B2")
    assert any(t["kind"] == "spill" and t["value"] == "#" for t in toks)
    assert translate_formula("=B2+$C$1", "B2", "D5") == "=D5+$C$1"
    with pytest.raises(ValueError): parse_formula("=SUM(1,")


def test_new_standard_excel_functions():
    wb = Workbook.new()
    sh = wb["Sheet1"]
    sh["A1:A5"] = [[10], [20], [30], [40], [50]]
    sh["B1"] = "=IFS(A1>20,1,A1=10,99)"
    sh["B2"] = '=SWITCH(A2,10,"ten",20,"twenty","other")'
    sh["B3"] = '=CHOOSE(2,"x","y","z")'
    sh["B4"] = "=ISNA(#N/A)"
    sh["B5"] = "=ISERR(#DIV/0!)"
    sh["B6"] = "=ISERR(#N/A)"
    sh["B7"] = "=POWER(2,5)"
    sh["B8"] = "=SQRT(81)"
    sh["B9"] = "=LN(EXP(3))"
    sh["B10"] = '=FIND("b","abc")'
    sh["B11"] = '=SEARCH("B","abc")'
    sh["B12"] = '=REPLACE("abcdef",2,3,"XY")'
    sh["B13"] = "=MEDIAN(A1:A5)"
    sh["B14"] = "=LARGE(A1:A5,2)"
    sh["B15"] = "=SMALL(A1:A5,2)"
    sh["B16"] = "=RANK(40,A1:A5)"
    sh["B17"] = "=ROW(C7)"
    sh["B18"] = "=COLUMN(C7)"
    sh["B19"] = "=TODAY()"
    sh["B20"] = "=NOW()"
    sh["C1:E2"] = [["a", "b", "c"], [100, 200, 300]]
    sh["B21"] = '=HLOOKUP("b",C1:E2,2,FALSE)'
    fixed = dt.datetime(2026, 6, 15, 12, 0, 0)
    rep = wb.recalculate(fixed_now=fixed)
    assert rep["unsupported"] == []
    assert sh["B1"].value == 99
    assert sh["B2"].value == "twenty"
    assert sh["B3"].value == "y"
    assert sh["B4"].value is True
    assert sh["B5"].value is True
    assert sh["B6"].value is False
    assert sh["B7"].value == 32
    assert sh["B8"].value == 9
    assert abs(sh["B9"].value - 3.0) < 1e-9
    assert sh["B10"].value == 2
    assert sh["B11"].value == 2
    assert sh["B12"].value == "aXYef"
    assert sh["B13"].value == 30
    assert sh["B14"].value == 40
    assert sh["B15"].value == 20
    assert sh["B16"].value == 2
    assert sh["B17"].value == 7
    assert sh["B18"].value == 3
    assert from_excel(sh["B19"].value) == dt.date(2026, 6, 15)
    assert from_excel(sh["B20"].value) == fixed
    assert sh["B21"].value == 200


def test_bounded_trace_and_workbook_metadata():
    wb = Workbook.new()
    sh = wb["Sheet1"]
    sh["A1"] = 10
    sh["B1"] = "=A1*2"
    sh["C1"] = "=B1+1"
    sh["D1"] = '=INDIRECT("A1")'
    wb.set_defined_name("TaxRate", "0.19")
    assert wb.names["TaxRate"] == "0.19"
    assert wb.remove_defined_name("TaxRate") is True
    assert sh.protected is False
    tr = wb.trace("Sheet1", "A1", direction="dependents", max_nodes=2)
    assert tr["truncated"] is True
    tr_range = wb.trace("Sheet1", "B1:D1", direction="precedents")
    assert tr_range["unresolved_volatile"] is True
    xml_parse_check("<root><child/></root>")


def test_charts_and_pdf_render_with_fastpdfium(tmp_path):
    wb = Workbook.new()
    sh = wb["Sheet1"]
    sh["A1:D3"] = [["Method", "Low", "Span", "High"], ["DCF", 20, 20, 40], ["Peers", 25, 20, 45]]
    sh.add_range_bar_chart("F2", title="Valuation Summary", categories_ref="'Sheet1'!A2:A3", categories=["DCF", "Peers"], lower_ref="'Sheet1'!B2:B3",
        lower_values=[20, 25], span_ref="'Sheet1'!C2:C3", span_values=[20, 20], upper_values=[40, 45], colors=["17365D", "8DB4E2"],
        label_colors=["FFFFFF", "172033"], minimum=15, maximum=65, major_unit=5)
    reopened = Workbook.from_bytes(wb.to_bytes())
    import xml.etree.ElementTree as ET
    ET.fromstring(reopened.package.read("xl/worksheets/sheet1.xml"))
    charts = reopened["Sheet1"].charts
    assert len(charts) == 1
    assert charts[0]["title"] == "Valuation Summary"
    assert charts[0]["data_labels"][1][0]["format"] == '"$40.00"'
    assert charts[0]["data_labels"][1][0]["source_linked"] is False
    parsed = describe_chart_xml(charts[0]["raw"]["chart_xml"])
    assert parsed["series_count"] == 2

    pdf_path = tmp_path / "candidate.pdf"
    reopened.export_pdf(pdf_path)
    raw = pdf_path.read_bytes()
    assert raw.startswith(b"%PDF-1.4") and b"%%EOF" in raw
    assert b"Valuation Summary" in raw and b"DCF" in raw

    import importlib.util
    if importlib.util.find_spec("pypdfium2") and importlib.util.find_spec("fastpdfium"):
        import importlib, pypdfium2 as pdfium
        importlib.import_module("fastpdfium.core")
        pdf = pdfium.PdfDocument(str(pdf_path))
        assert len(pdf) == 2
        assert "Valuation Summary" in pdf[1].text()
        img = pdf[0].preview(dpi=72)
        assert img.width > 100 and img.height > 100


def test_readonly_sheet_and_cell_metadata():
    wb = Workbook.new()
    sh = wb.active
    assert sh.name == "Sheet1"
    assert wb.has_vba is False
    sh["A1"] = "Header"
    sh["B1"] = 42
    sh["C1"] = "=B1*2"
    sh.xml('<mergeCells count="1"><mergeCell ref="A2:B2"/></mergeCells>')
    sh.xml('<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="D1:D5"><formula1>"Yes,No"</formula1></dataValidation></dataValidations>')
    wb.set_defined_name("_xlnm.Print_Area", "Sheet1!$A$1:$C$5", local_sheet_id=0)
    reopened = Workbook.from_bytes(wb.to_bytes())
    rsh = reopened.active
    assert rsh.sheet_state == "visible"
    assert rsh.print_area == "Sheet1!$A$1:$C$5"
    assert rsh.merged_cells == ["A2:B2"]
    assert rsh.hidden_rows == []
    assert rsh.hidden_columns == []
    assert rsh.comments == {}
    dvs = rsh.data_validations
    assert len(dvs) == 1 and dvs[0]["type"] == "list" and dvs[0]["sqref"] == "D1:D5" and dvs[0]["formula1"] == '"Yes,No"'
    cells = rsh.cells()
    assert [c["ref"] for c in cells] == ["A1", "B1", "C1"]
    assert cells[0]["data_type"] == "s" and cells[1]["data_type"] == "n" and cells[2]["data_type"] == "f"
    assert rsh["A1"].number_format == "General"
    assert rsh["A1"].font_bold is False
    st = rsh["A1"].style_info()
    assert st["number_format"] == "General" and st["font_bold"] is False

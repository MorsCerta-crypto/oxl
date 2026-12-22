//! OOXML DrawingML chart authoring and inspection (`<c:chartSpace>`).
//!
//! Covers standard bar/stacked-range and line charts without `openpyxl` or external libs.

use crate::error::{OxlError, Result};
use crate::xml::{NodeId, XmlTree};

#[derive(Debug, Clone, PartialEq)]
pub struct ChartAxisInfo {
    pub kind: String, pub id: Option<String>, pub position: Option<String>, pub cross_axis: Option<String>, pub visible: bool, pub tick_labels: Option<String>,
    pub title: String, pub min: Option<f64>, pub max: Option<f64>, pub major_unit: Option<f64>, pub num_fmt: Option<String>, pub orientation: Option<String>
}

#[derive(Debug, Clone, PartialEq)]
pub struct ChartDataLabelInfo {
    pub index: usize, pub format: Option<String>, pub position: Option<String>, pub source_linked: Option<bool>, pub color: Option<String>
}

#[derive(Debug, Clone, PartialEq)]
pub struct ChartSeriesInfo {
    pub index: usize, pub title: String, pub values_ref: Option<String>, pub cat_ref: Option<String>, pub cat_axis_id: Option<String>, pub values: Vec<f64>,
    pub categories: Vec<String>, pub no_fill: bool, pub solid_fill: Option<String>, pub point_colors: Vec<Option<String>>,
    pub data_labels: Vec<ChartDataLabelInfo>, pub trendline_type: Option<String>, pub trendline_name: Option<String>
}

#[derive(Debug, Clone, PartialEq)]
pub struct ChartInfo {
    pub title: String, pub chart_type: String, pub chart_types: Vec<String>, pub bar_direction: Option<String>, pub grouping: Option<String>,
    pub series_count: usize, pub series_refs: Vec<String>, pub y_axis_ids: Vec<String>, pub value_axis: Option<ChartAxisInfo>,
    pub category_axis: Option<ChartAxisInfo>, pub axes: Vec<ChartAxisInfo>, pub series: Vec<ChartSeriesInfo>, pub raw_xml: String
}

fn find_descendants_local(tree: &XmlTree, start: NodeId, local: &str, out: &mut Vec<NodeId>) {
    for cid in tree.child_elements(start) {
        if tree.element(cid).is_some_and(|e| e.local_name() == local) { out.push(cid); }
        find_descendants_local(tree, cid, local, out);
    }
}

fn first_descendant_local(tree: &XmlTree, start: NodeId, local: &str) -> Option<NodeId> {
    for cid in tree.child_elements(start) {
        if tree.element(cid).is_some_and(|e| e.local_name() == local) { return Some(cid); }
        if let Some(found) = first_descendant_local(tree, cid, local) { return Some(found); }
    }
    None
}

fn child_val(tree: &XmlTree, parent: NodeId, child_local: &str) -> Option<String> {
    tree.find_child_local(parent, child_local).and_then(|id| tree.element(id)).and_then(|el| el.attr("val")).map(str::to_string)
}

fn collect_text_t(tree: &XmlTree, node: NodeId) -> String {
    let mut ts = Vec::new();
    find_descendants_local(tree, node, "t", &mut ts);
    let mut out = String::new();
    for tid in ts { out.push_str(&tree.text_content(tid)); }
    out
}

fn parse_srgb(tree: &XmlTree, node: NodeId) -> Option<String> {
    first_descendant_local(tree, node, "srgbClr").and_then(|id| tree.element(id)).and_then(|el| el.attr("val")).map(|s| s.to_ascii_uppercase())
}

fn parse_num_cache(tree: &XmlTree, node: NodeId) -> Vec<f64> {
    let Some(cache) = first_descendant_local(tree, node, "numCache") else { return Vec::new(); };
    let mut pts: Vec<(usize, f64)> = Vec::new();
    for pt in tree.find_children_local(cache, "pt") {
        let idx = tree.element(pt).and_then(|e| e.attr("idx")).and_then(|s| s.parse::<usize>().ok()).unwrap_or(pts.len());
        let val = tree.find_child_local(pt, "v").and_then(|v| tree.text_content(v).trim().parse::<f64>().ok());
        if let Some(v) = val { pts.push((idx, v)); }
    }
    pts.sort_by_key(|(i, _)| *i);
    pts.into_iter().map(|(_, v)| v).collect()
}

fn parse_str_cache(tree: &XmlTree, node: NodeId) -> Vec<String> {
    if let Some(cache) = first_descendant_local(tree, node, "strCache") {
        let mut pts: Vec<(usize, String)> = Vec::new();
        for pt in tree.find_children_local(cache, "pt") {
            let idx = tree.element(pt).and_then(|e| e.attr("idx")).and_then(|s| s.parse::<usize>().ok()).unwrap_or(pts.len());
            let val = tree.find_child_local(pt, "v").map(|v| tree.text_content(v)).unwrap_or_default();
            pts.push((idx, val));
        }
        pts.sort_by_key(|(i, _)| *i);
        return pts.into_iter().map(|(_, v)| v).collect();
    }
    if let Some(cache) = first_descendant_local(tree, node, "numCache") {
        let mut pts: Vec<(usize, String)> = Vec::new();
        for pt in tree.find_children_local(cache, "pt") {
            let idx = tree.element(pt).and_then(|e| e.attr("idx")).and_then(|s| s.parse::<usize>().ok()).unwrap_or(pts.len());
            let val = tree.find_child_local(pt, "v").map(|v| tree.text_content(v)).unwrap_or_default();
            pts.push((idx, val));
        }
        pts.sort_by_key(|(i, _)| *i);
        return pts.into_iter().map(|(_, v)| v).collect();
    }
    Vec::new()
}

/// Parse an OOXML chart XML part (`xl/charts/chart*.xml`) into structured metadata.
pub fn parse_chart_xml(xml_bytes: &[u8]) -> Result<ChartInfo> {
    let raw_xml = String::from_utf8_lossy(xml_bytes).into_owned();
    let tree = XmlTree::parse(xml_bytes)?;
    let root = tree.root().ok_or_else(|| OxlError::Xml("empty chart XML".into()))?;
    let chart_node = first_descendant_local(&tree, root, "chart").ok_or_else(|| OxlError::Xml("missing <c:chart> element".into()))?;

    let title = tree.find_child_local(chart_node, "title").map(|t| collect_text_t(&tree, t)).unwrap_or_default();
    let plot_area = tree.find_child_local(chart_node, "plotArea");

    let mut axes = Vec::new();
    let mut value_axis: Option<ChartAxisInfo> = None;
    let mut category_axis: Option<ChartAxisInfo> = None;
    let mut chart_types = Vec::new();
    let mut bar_direction = None;
    let mut grouping = None;
    let mut y_axis_ids = Vec::new();
    let mut series_out = Vec::new();
    let mut series_refs = Vec::new();

    if let Some(pa) = plot_area {
        // Axes
        for cid in tree.child_elements(pa) {
            let Some(el) = tree.element(cid) else { continue; };
            let kind = el.local_name();
            if !matches!(kind, "catAx" | "dateAx" | "valAx" | "serAx") { continue; }
            let scaling = tree.find_child_local(cid, "scaling");
            let nf_el = tree.find_child_local(cid, "numFmt").and_then(|id| tree.element(id));
            let ax = ChartAxisInfo { kind: kind.to_string(), id: child_val(&tree, cid, "axId"), position: child_val(&tree, cid, "axPos"),
                cross_axis: child_val(&tree, cid, "crossAx"),
                visible: child_val(&tree, cid, "delete").is_none_or(|v| v != "1" && !v.eq_ignore_ascii_case("true")),
                tick_labels: child_val(&tree, cid, "tickLblPos"),
                title: tree.find_child_local(cid, "title").map(|t| collect_text_t(&tree, t)).unwrap_or_default(),
                min: scaling.and_then(|s| child_val(&tree, s, "min")).and_then(|v| v.parse().ok()),
                max: scaling.and_then(|s| child_val(&tree, s, "max")).and_then(|v| v.parse().ok()),
                major_unit: child_val(&tree, cid, "majorUnit").and_then(|v| v.parse().ok()),
                num_fmt: nf_el.and_then(|e| e.attr("formatCode")).map(str::to_string), orientation: scaling.and_then(|s| child_val(&tree, s, "orientation")) };
            if kind == "valAx" && value_axis.is_none() { value_axis = Some(ax.clone()); }
            if matches!(kind, "catAx" | "dateAx") && category_axis.is_none() { category_axis = Some(ax.clone()); }
            axes.push(ax);
        }

        // Chart plot elements
        for cid in tree.child_elements(pa) {
            let Some(el) = tree.element(cid) else { continue; };
            let local = el.local_name();
            if !local.ends_with("Chart") { continue; }
            let friendly = match local {
                "barChart" => "BarChart", "lineChart" => "LineChart", "pieChart" => "PieChart", "areaChart" => "AreaChart", "scatterChart" => "ScatterChart",
                other => other
            };
            chart_types.push(friendly.to_string());
            if local == "barChart" && bar_direction.is_none() { bar_direction = child_val(&tree, cid, "barDir"); }
            if grouping.is_none() { grouping = child_val(&tree, cid, "grouping"); }

            let ax_ids: Vec<String> =
                tree.find_children_local(cid, "axId").into_iter().filter_map(|id| tree.element(id).and_then(|e| e.attr("val")).map(str::to_string)).collect();
            let cat_ax_id = ax_ids.first().cloned();
            if let Some(y_id) = ax_ids.get(1) { y_axis_ids.push(y_id.clone()); }

            for ser_id in tree.find_children_local(cid, "ser") {
                let s_idx = child_val(&tree, ser_id, "idx").and_then(|s| s.parse::<usize>().ok()).unwrap_or(series_out.len());
                let s_title = tree.find_child_local(ser_id, "tx")
                    .map(|tx| if let Some(v) = first_descendant_local(&tree, tx, "v") { tree.text_content(v) } else { collect_text_t(&tree, tx) })
                    .unwrap_or_default();

                let sp_pr = tree.find_child_local(ser_id, "spPr");
                let no_fill = sp_pr.is_some_and(|sp| tree.find_child_local(sp, "noFill").is_some());
                let solid_fill = sp_pr.and_then(|sp| tree.find_child_local(sp, "solidFill")).and_then(|sf| parse_srgb(&tree, sf));

                let mut values_ref = None;
                let mut values = Vec::new();
                if let Some(val_node) = tree.find_child_local(ser_id, "val") {
                    if let Some(f_node) = first_descendant_local(&tree, val_node, "f") {
                        let ftxt = tree.text_content(f_node);
                        if !ftxt.is_empty() {
                            values_ref = Some(ftxt.clone());
                            series_refs.push(ftxt);
                        }
                    }
                    values = parse_num_cache(&tree, val_node);
                }

                let mut cat_ref = None;
                let mut categories = Vec::new();
                if let Some(cat_node) = tree.find_child_local(ser_id, "cat") {
                    if let Some(f_node) = first_descendant_local(&tree, cat_node, "f") {
                        let ftxt = tree.text_content(f_node);
                        if !ftxt.is_empty() {
                            cat_ref = Some(ftxt.clone());
                            series_refs.push(ftxt);
                        }
                    }
                    categories = parse_str_cache(&tree, cat_node);
                }

                // Data points
                let mut dpts: Vec<(usize, Option<String>)> = Vec::new();
                for dp in tree.find_children_local(ser_id, "dPt") {
                    let idx = child_val(&tree, dp, "idx").and_then(|s| s.parse::<usize>().ok()).unwrap_or(dpts.len());
                    let color = tree.find_child_local(dp, "spPr").and_then(|sp| tree.find_child_local(sp, "solidFill")).and_then(|sf| parse_srgb(&tree, sf));
                    dpts.push((idx, color));
                }
                dpts.sort_by_key(|(i, _)| *i);
                let point_colors = dpts.into_iter().map(|(_, c)| c).collect();

                // Data labels
                let mut dlbls_out = Vec::new();
                if let Some(dlbls) = tree.find_child_local(ser_id, "dLbls") {
                    for dl in tree.find_children_local(dlbls, "dLbl") {
                        let idx = child_val(&tree, dl, "idx").and_then(|s| s.parse::<usize>().ok()).unwrap_or(dlbls_out.len());
                        let nf = tree.find_child_local(dl, "numFmt").and_then(|id| tree.element(id));
                        let format = nf.and_then(|e| e.attr("formatCode")).map(str::to_string);
                        let source_linked = nf.and_then(|e| e.attr("sourceLinked")).map(|v| v == "1" || v.eq_ignore_ascii_case("true"));
                        let position = child_val(&tree, dl, "dLblPos");
                        let color = tree.find_child_local(dl, "txPr").and_then(|tx| parse_srgb(&tree, tx));
                        dlbls_out.push(ChartDataLabelInfo { index: idx, format, position, source_linked, color });
                    }
                }

                // Trendline
                let mut trendline_type = None;
                let mut trendline_name = None;
                if let Some(tl) = tree.find_child_local(ser_id, "trendline") {
                    trendline_type = child_val(&tree, tl, "trendlineType");
                    trendline_name = tree.find_child_local(tl, "name").map(|n| tree.text_content(n));
                }

                series_out.push(ChartSeriesInfo { index: s_idx, title: s_title, values_ref, cat_ref, cat_axis_id: cat_ax_id.clone(), values, categories,
                    no_fill, solid_fill, point_colors, data_labels: dlbls_out, trendline_type, trendline_name });
            }
        }
    }

    let chart_type = chart_types.first().cloned().unwrap_or_else(|| "Chart".into());
    Ok(ChartInfo { title, chart_type, chart_types, bar_direction, grouping, series_count: series_out.len(), series_refs, y_axis_ids, value_axis, category_axis,
        axes, series: series_out, raw_xml })
}

pub fn xml_escape(s: &str) -> String { s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;").replace('\'', "&apos;") }

/// Specification for authoring a standard bar/stacked-range chart in OOXML.
#[derive(Debug, Clone)]
pub struct BarChartSpec {
    pub title: String,
    pub bar_dir: String,  // "bar" or "col"
    pub grouping: String, // "stacked", "clustered"
    pub categories_ref: String,
    pub categories: Vec<String>,
    pub lower_ref: String,
    pub lower_values: Vec<f64>,
    pub span_ref: String,
    pub span_values: Vec<f64>,
    pub upper_values: Vec<f64>,
    pub colors: Vec<String>,
    pub label_colors: Vec<String>,
    pub min: f64,
    pub max: f64,
    pub major_unit: f64,
    pub num_fmt: String,
}

/// Build an OOXML `<c:chartSpace>` XML document for a stacked range bar chart.
pub fn build_range_bar_chart_xml(spec: &BarChartSpec) -> String {
    let mut xml = String::with_capacity(4096);
    xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
    xml.push_str(r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#);
    xml.push_str(r#"<c:chart>"#);
    if !spec.title.is_empty() {
        xml.push_str(&format!(
            r#"<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>"#,
            xml_escape(&spec.title)
        ));
    }
    xml.push_str(r#"<c:plotArea><c:layout/><c:barChart>"#);
    xml.push_str(&format!(r#"<c:barDir val="{}"/><c:grouping val="{}"/>"#, xml_escape(&spec.bar_dir), xml_escape(&spec.grouping)));
    xml.push_str(r#"<c:varyColors val="0"/>"#);

    // Series 0: lower (transparent spacer)
    xml.push_str(r#"<c:ser><c:idx val="0"/><c:order val="0"/>"#);
    xml.push_str(r#"<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>"#);
    xml.push_str(r#"<c:dLbls>"#);
    for (i, v) in spec.lower_values.iter().enumerate() {
        xml.push_str(&format!(
            r#"<c:dLbl><c:idx val="{i}"/><c:numFmt formatCode="&quot;${v:.2}&quot;" sourceLinked="0"/><c:dLblPos val="inEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/></c:dLbl>"#
        ));
    }
    xml.push_str(r#"<c:dLblPos val="inEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/></c:dLbls>"#);
    push_str_cat(&mut xml, &spec.categories_ref, &spec.categories);
    push_num_val(&mut xml, &spec.lower_ref, &spec.lower_values);
    xml.push_str(r#"</c:ser>"#);

    // Series 1: span (visible colored bars + upper labels)
    xml.push_str(r#"<c:ser><c:idx val="1"/><c:order val="1"/>"#);
    for (i, c) in spec.colors.iter().enumerate() {
        xml.push_str(&format!(
            r#"<c:dPt><c:idx val="{i}"/><c:spPr><a:solidFill><a:srgbClr val="{}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:dPt>"#,
            xml_escape(&c.to_ascii_uppercase())
        ));
    }
    xml.push_str(r#"<c:dLbls>"#);
    for (i, v) in spec.upper_values.iter().enumerate() {
        let txpr = spec.label_colors.get(i).map(|lc| {
            format!(
                r#"<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000"><a:solidFill><a:srgbClr val="{}"/></a:solidFill></a:defRPr></a:pPr></a:p></c:txPr>"#,
                xml_escape(&lc.to_ascii_uppercase())
            )
        }).unwrap_or_default();
        xml.push_str(&format!(
            r#"<c:dLbl><c:idx val="{i}"/><c:numFmt formatCode="&quot;${v:.2}&quot;" sourceLinked="0"/>{txpr}<c:dLblPos val="inEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/></c:dLbl>"#
        ));
    }
    xml.push_str(r#"<c:dLblPos val="inEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/></c:dLbls>"#);
    push_str_cat(&mut xml, &spec.categories_ref, &spec.categories);
    push_num_val(&mut xml, &spec.span_ref, &spec.span_values);
    xml.push_str(r#"</c:ser>"#);

    xml.push_str(r#"<c:overlap val="100"/><c:axId val="10"/><c:axId val="20"/></c:barChart>"#);
    // Category axis
    xml.push_str(r#"<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:tickLblPos val="nextTo"/><c:crossAx val="20"/><c:crosses val="autoZero"/></c:catAx>"#);
    // Value axis
    xml.push_str(&format!(
        r#"<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/><c:max val="{}"/><c:min val="{}"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="{}" sourceLinked="0"/><c:majorUnit val="{}"/><c:tickLblPos val="nextTo"/><c:crossAx val="10"/><c:crosses val="max"/></c:valAx>"#,
        spec.max, spec.min, xml_escape(&spec.num_fmt), spec.major_unit
    ));
    xml.push_str(r#"</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>"#);
    xml
}

#[derive(Debug, Clone)]
pub struct LineSeriesSpec {
    pub title: String, pub values_ref: String, pub values: Vec<f64>, pub categories_ref: String, pub categories: Vec<String>, pub color: Option<String>,
    pub trendline_type: Option<String>, pub trendline_name: Option<String>
}

#[derive(Debug, Clone)]
pub struct LineChartSpec {
    pub title: String, pub series: Vec<LineSeriesSpec>, pub min: Option<f64>, pub max: Option<f64>, pub major_unit: Option<f64>, pub primary_cat_title: String,
    pub secondary_cat_title: String
}

/// Build an OOXML `<c:chartSpace>` XML document for a line chart.
pub fn build_line_chart_xml(spec: &LineChartSpec) -> String {
    let mut xml = String::with_capacity(4096);
    xml.push_str(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#);
    xml.push_str(r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">"#);
    xml.push_str(r#"<c:chart>"#);
    if !spec.title.is_empty() {
        xml.push_str(&format!(
            r#"<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>"#,
            xml_escape(&spec.title)
        ));
    }
    xml.push_str(r#"<c:plotArea><c:layout/><c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>"#);
    for (i, s) in spec.series.iter().enumerate() {
        xml.push_str(&format!(r#"<c:ser><c:idx val="{i}"/><c:order val="{i}"/>"#));
        if !s.title.is_empty() { xml.push_str(&format!(r#"<c:tx><c:v>{}</c:v></c:tx>"#, xml_escape(&s.title))); }
        if let Some(ref c) = s.color {
            xml.push_str(&format!(r#"<c:spPr><a:ln><a:solidFill><a:srgbClr val="{}"/></a:solidFill></a:ln></c:spPr>"#, xml_escape(&c.to_ascii_uppercase())));
        }
        if let Some(ref tt) = s.trendline_type {
            let name_el = s.trendline_name.as_ref().map(|n| format!(r#"<c:name>{}</c:name>"#, xml_escape(n))).unwrap_or_default();
            xml.push_str(&format!(r#"<c:trendline>{name_el}<c:trendlineType val="{}"/></c:trendline>"#, xml_escape(tt)));
        }
        push_str_cat(&mut xml, &s.categories_ref, &s.categories);
        push_num_val(&mut xml, &s.values_ref, &s.values);
        xml.push_str(r#"</c:ser>"#);
    }
    xml.push_str(r#"<c:axId val="10"/><c:axId val="20"/></c:lineChart>"#);
    let cat_title = if spec.primary_cat_title.is_empty() { String::new() } else {
        format!(
            r#"<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>"#,
            xml_escape(&spec.primary_cat_title)
        )
    };
    xml.push_str(&format!(
        r#"<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>{cat_title}<c:tickLblPos val="nextTo"/><c:crossAx val="20"/><c:crosses val="autoZero"/></c:catAx>"#
    ));
    let mut scaling = String::from(r#"<c:orientation val="minMax"/>"#);
    if let Some(mx) = spec.max { scaling.push_str(&format!(r#"<c:max val="{mx}"/>"#)); }
    if let Some(mn) = spec.min { scaling.push_str(&format!(r#"<c:min val="{mn}"/>"#)); }
    let maj = spec.major_unit.map(|u| format!(r#"<c:majorUnit val="{u}"/>"#)).unwrap_or_default();
    xml.push_str(&format!(
        r#"<c:valAx><c:axId val="20"/><c:scaling>{scaling}</c:scaling><c:delete val="0"/><c:axPos val="l"/>{maj}<c:tickLblPos val="nextTo"/><c:crossAx val="10"/><c:crosses val="autoZero"/></c:valAx>"#
    ));
    xml.push_str(r#"</c:plotArea><c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>"#);
    xml
}

fn push_str_cat(xml: &mut String, f_ref: &str, items: &[String]) {
    xml.push_str(&format!(r#"<c:cat><c:strRef><c:f>{}</c:f><c:strCache><c:ptCount val="{}"/>"#, xml_escape(f_ref), items.len()));
    for (i, item) in items.iter().enumerate() { xml.push_str(&format!(r#"<c:pt idx="{i}"><c:v>{}</c:v></c:pt>"#, xml_escape(item))); }
    xml.push_str(r#"</c:strCache></c:strRef></c:cat>"#);
}

fn push_num_val(xml: &mut String, f_ref: &str, items: &[f64]) {
    xml.push_str(&format!(r#"<c:val><c:numRef><c:f>{}</c:f><c:numCache><c:ptCount val="{}"/>"#, xml_escape(f_ref), items.len()));
    for (i, v) in items.iter().enumerate() { xml.push_str(&format!(r#"<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>"#)); }
    xml.push_str(r#"</c:numCache></c:numRef></c:val>"#);
}

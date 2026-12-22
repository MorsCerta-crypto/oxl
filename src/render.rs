//! Zero-dependency pure-Rust PDF 1.4 vector emitter for `oxl` workbooks.
//!
//! Renders standard worksheet grids (values, headers, borders) and OOXML bar/stacked-range/line
//! charts using standard PDF Type1 Helvetica fonts (`F1` regular, `F2` bold). Output PDFs feed
//! directly into `fastpdfium` for PNG rendering and deterministic text extraction.

use crate::chart::ChartInfo;
use crate::coord::CellRef;
use crate::error::Result;
use crate::workbook::Workbook;
use std::fs;
use std::path::Path;

const PAGE_W: f64 = 792.0; // Letter landscape (pt)
const PAGE_H: f64 = 612.0;
const MARGIN: f64 = 36.0;

struct PdfDoc { objects: Vec<Vec<u8>>, page_ids: Vec<usize> }

impl PdfDoc {
    fn new() -> Self { Self { objects: Vec::new(), page_ids: Vec::new() } }

    fn add_obj(&mut self, body: Vec<u8>) -> usize {
        self.objects.push(body);
        self.objects.len() // 1-based PDF object number
    }

    fn add_page(&mut self, content_stream: &str, font_reg_id: usize, font_bold_id: usize, pages_id: usize) {
        let bytes = content_stream.as_bytes();
        let stream_obj = format!("<< /Length {} >>\nstream\n{content_stream}\nendstream", bytes.len()).into_bytes();
        let content_id = self.add_obj(stream_obj);
        let page_obj = format!(
            "<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 {PAGE_W:.1} {PAGE_H:.1}] /Resources << /Font << /F1 {font_reg_id} 0 R /F2 {font_bold_id} 0 R >> >> /Contents {content_id} 0 R >>"
        ).into_bytes();
        let pid = self.add_obj(page_obj);
        self.page_ids.push(pid);
    }

    fn finish(mut self, pages_id: usize, catalog_id: usize) -> Vec<u8> {
        let kids = self.page_ids.iter().map(|id| format!("{id} 0 R")).collect::<Vec<_>>().join(" ");
        self.objects[pages_id - 1] = format!("<< /Type /Pages /Kids [{kids}] /Count {} >>", self.page_ids.len()).into_bytes();
        self.objects[catalog_id - 1] = format!("<< /Type /Catalog /Pages {pages_id} 0 R >>").into_bytes();

        let mut out = Vec::with_capacity(8192);
        out.extend_from_slice(b"%PDF-1.4\n%\xE2\xE3\xCF\xD3\n");
        let mut offsets = Vec::with_capacity(self.objects.len() + 1);
        offsets.push(0usize);
        for (i, obj) in self.objects.iter().enumerate() {
            offsets.push(out.len());
            out.extend_from_slice(format!("{} 0 obj\n", i + 1).as_bytes());
            out.extend_from_slice(obj);
            out.extend_from_slice(b"\nendobj\n");
        }
        let xref_pos = out.len();
        out.extend_from_slice(format!("xref\n0 {}\n", self.objects.len() + 1).as_bytes());
        out.extend_from_slice(b"0000000000 65535 f \n");
        for off in offsets.iter().skip(1) { out.extend_from_slice(format!("{off:010} 00000 n \n").as_bytes()); }
        out.extend_from_slice(format!("trailer\n<< /Size {} /Root {catalog_id} 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n", self.objects.len() + 1).as_bytes());
        out
    }
}

fn pdf_escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        let code = ch as u32;
        match ch {
            '\\' => out.push_str(r"\\"),
            '(' => out.push_str(r"\("),
            ')' => out.push_str(r"\)"),
            '\r' | '\n' => out.push(' '),
            c if (0x20..=0x7E).contains(&code) => out.push(c),
            // Common Latin-1 / Euro characters mapped for WinAnsiEncoding
            '€' => out.push_str(r"\200"),
            '–' => out.push_str(r"\226"),
            '—' => out.push_str(r"\227"),
            _c if (0xA0..=0xFF).contains(&code) => out.push_str(&format!(r"\{code:03o}")),
            _ => out.push('?'),
        }
    }
    out
}

fn parse_rgb(hex: &str) -> (f64, f64, f64) {
    let h = hex.trim().trim_start_matches('#');
    if h.len() != 6 { return (0.09, 0.21, 0.36); }
    let r = u8::from_str_radix(&h[0..2], 16).unwrap_or(23) as f64 / 255.0;
    let g = u8::from_str_radix(&h[2..4], 16).unwrap_or(54) as f64 / 255.0;
    let b = u8::from_str_radix(&h[4..6], 16).unwrap_or(93) as f64 / 255.0;
    (r, g, b)
}

fn truncate_text(s: &str, max_chars: usize) -> String {
    if s.chars().count() <= max_chars { return s.to_string(); }
    let mut out: String = s.chars().take(max_chars.saturating_sub(1)).collect();
    out.push('.');
    out
}

fn draw_text(buf: &mut String, font: &str, size: f64, x: f64, y: f64, rgb: (f64, f64, f64), text: &str) {
    buf.push_str(&format!("q {:.3} {:.3} {:.3} rg BT /{font} {size:.1} Tf {x:.2} {y:.2} Td ({}) Tj ET Q\n", rgb.0, rgb.1, rgb.2, pdf_escape(text)));
}

fn render_sheet_pages(wb: &Workbook, sheet: &str, doc: &mut PdfDoc, f1: usize, f2: usize, pages_id: usize) -> Result<()> {
    let cells = wb.occupied_cells(sheet)?;
    let (max_r, max_c) = if cells.is_empty() { (1u32, 1u32) } else {
        let mr = cells.iter().map(|c| c.row).max().unwrap_or(1);
        let mc = cells.iter().map(|c| c.col).max().unwrap_or(1);
        (mr, mc)
    };
    let usable_w = PAGE_W - 2.0 * MARGIN;
    let usable_h = PAGE_H - 2.0 * MARGIN - 28.0; // leave header space
    let row_h = 16.0;
    let col_w = 78.0;
    let gutter_w = 28.0;
    let cols_per_page = (((usable_w - gutter_w) / col_w).floor() as u32).max(1);
    let rows_per_page = (((usable_h - row_h) / row_h).floor() as u32).max(1);

    let mut r_start = 1u32;
    while r_start <= max_r {
        let r_end = (r_start + rows_per_page - 1).min(max_r);
        let mut c_start = 1u32;
        while c_start <= max_c {
            let c_end = (c_start + cols_per_page - 1).min(max_c);
            let mut s = String::with_capacity(4096);
            // Title
            draw_text(&mut s, "F2", 12.0, MARGIN, PAGE_H - MARGIN, (0.09, 0.13, 0.20), sheet);
            let sub = format!("Rows {r_start}-{r_end}, Cols {}-{}", CellRef::col_letters(c_start), CellRef::col_letters(c_end));
            draw_text(&mut s, "F1", 8.0, MARGIN + 220.0, PAGE_H - MARGIN, (0.4, 0.45, 0.52), &sub);

            let top_y = PAGE_H - MARGIN - 18.0;
            let n_cols = c_end - c_start + 1;
            let table_w = gutter_w + n_cols as f64 * col_w;

            // Header background
            s.push_str(&format!("q 0.92 0.94 0.97 rg {MARGIN:.2} {:.2} {table_w:.2} {row_h:.2} re f Q\n", top_y - row_h));
            s.push_str("q 0.78 0.82 0.88 RG 0.5 w\n");
            for ci in 0..=n_cols {
                let x = MARGIN + gutter_w + ci as f64 * col_w;
                let n_rows = (r_end - r_start + 2) as f64;
                s.push_str(&format!("{x:.2} {top_y:.2} m {x:.2} {:.2} l S\n", top_y - n_rows * row_h));
            }
            for ri in 0..=(r_end - r_start + 2) {
                let y = top_y - ri as f64 * row_h;
                s.push_str(&format!("{MARGIN:.2} {y:.2} m {:.2} {y:.2} l S\n", MARGIN + table_w));
            }
            s.push_str("Q\n");

            // Column headers
            for c in c_start..=c_end {
                let x = MARGIN + gutter_w + (c - c_start) as f64 * col_w + 4.0;
                draw_text(&mut s, "F2", 7.5, x, top_y - 11.0, (0.2, 0.25, 0.35), &CellRef::col_letters(c));
            }

            // Rows & cell values
            for r in r_start..=r_end {
                let y = top_y - (r - r_start + 1) as f64 * row_h;
                draw_text(&mut s, "F1", 7.0, MARGIN + 4.0, y - 11.0, (0.4, 0.45, 0.52), &r.to_string());
                for c in c_start..=c_end {
                    let info = wb.get_cell_by_ref(sheet, CellRef { row: r, col: c })?;
                    if let Some(txt) = info.value.as_display_string() {
                        let x = MARGIN + gutter_w + (c - c_start) as f64 * col_w + 4.0;
                        let max_ch = ((col_w - 8.0) / 4.3).floor().max(4.0) as usize;
                        draw_text(&mut s, "F1", 7.5, x, y - 11.0, (0.1, 0.12, 0.16), &truncate_text(&txt, max_ch));
                    }
                }
            }

            doc.add_page(&s, f1, f2, pages_id);
            c_start = c_end + 1;
        }
        r_start = r_end + 1;
    }
    Ok(())
}

fn render_chart_page(sheet: &str, chart: &ChartInfo, doc: &mut PdfDoc, f1: usize, f2: usize, pages_id: usize) {
    let mut s = String::with_capacity(4096);
    let title = if chart.title.is_empty() { format!("{sheet} ({})", chart.chart_type) } else { chart.title.clone() };
    draw_text(&mut s, "F2", 14.0, MARGIN, PAGE_H - MARGIN, (0.09, 0.13, 0.20), &title);
    draw_text(&mut s, "F1", 8.5, MARGIN, PAGE_H - MARGIN - 14.0, (0.4, 0.45, 0.52), &format!("Sheet: {sheet}  |  Type: {}", chart.chart_type));

    let px = MARGIN + 70.0;
    let py = MARGIN + 55.0;
    let pw = PAGE_W - 2.0 * MARGIN - 90.0;
    let ph = PAGE_H - 2.0 * MARGIN - 110.0;

    // Plot area border
    s.push_str(&format!("q 0.99 0.99 1.0 rg {px:.2} {py:.2} {pw:.2} {ph:.2} re f Q\n"));
    s.push_str(&format!("q 0.72 0.76 0.82 RG 0.7 w {px:.2} {py:.2} {pw:.2} {ph:.2} re S Q\n"));

    let is_bar = chart.chart_type == "BarChart" || chart.bar_direction.is_some();
    if is_bar && !chart.series.is_empty() {
        let cats = chart.series.iter().find(|ser| !ser.categories.is_empty()).map(|ser| ser.categories.as_slice()).unwrap_or(&[]);
        let n_cats = cats.len().max(chart.series[0].values.len()).max(1);
        let max_val = chart.value_axis.as_ref().and_then(|a| a.max).unwrap_or_else(|| {
            if chart.grouping.as_deref() == Some("stacked") {
                (0..n_cats).map(|i| chart.series.iter().map(|ser| ser.values.get(i).copied().unwrap_or(0.0)).sum::<f64>()).fold(0.0, f64::max).max(1.0)
            } else { chart.series.iter().flat_map(|ser| ser.values.iter().copied()).fold(0.0, f64::max).max(1.0) }
        });
        let min_val = chart.value_axis.as_ref().and_then(|a| a.min).unwrap_or(0.0);
        let span = (max_val - min_val).max(1e-9);
        let horizontal = chart.bar_direction.as_deref() == Some("bar");

        // Gridlines
        let steps = 5usize;
        s.push_str("q 0.88 0.90 0.94 RG 0.5 w\n");
        for i in 0..=steps {
            let frac = i as f64 / steps as f64;
            let val = min_val + frac * span;
            if horizontal {
                let gx = px + frac * pw;
                s.push_str(&format!("{gx:.2} {py:.2} m {gx:.2} {:.2} l S\n", py + ph));
                draw_text(&mut s, "F1", 7.5, gx - 10.0, py - 14.0, (0.3, 0.35, 0.42), &format!("{val:.1}"));
            } else {
                let gy = py + frac * ph;
                s.push_str(&format!("{px:.2} {gy:.2} m {:.2} {gy:.2} l S\n", px + pw));
                draw_text(&mut s, "F1", 7.5, px - 36.0, gy - 2.5, (0.3, 0.35, 0.42), &format!("{val:.1}"));
            }
        }
        s.push_str("Q\n");

        let band = if horizontal { ph / n_cats as f64 } else { pw / n_cats as f64 };
        let bar_t = (band * 0.55).max(8.0);
        let stacked = chart.grouping.as_deref() == Some("stacked");

        for i in 0..n_cats {
            let cat_lbl = cats.get(i).cloned().unwrap_or_else(|| format!("{}", i + 1));
            let mut acc = min_val;
            for (si, ser) in chart.series.iter().enumerate() {
                let v = ser.values.get(i).copied().unwrap_or(0.0);
                let start = if stacked { acc } else { min_val };
                let end = if stacked && si > 0 { acc + v } else { v };
                if stacked { acc = end; }
                if !ser.no_fill {
                    let hex = ser.point_colors.get(i).and_then(|c| c.as_deref()).or(ser.solid_fill.as_deref()).unwrap_or("17365D");
                    let (r, g, b) = parse_rgb(hex);
                    if horizontal {
                        let bx = px + ((start - min_val) / span).clamp(0.0, 1.0) * pw;
                        let bw = (((end - start) / span).max(0.0) * pw).min(px + pw - bx);
                        let by = py + ph - (i as f64 + 0.5) * band - bar_t / 2.0;
                        s.push_str(&format!("q {r:.3} {g:.3} {b:.3} rg {bx:.2} {by:.2} {bw:.2} {bar_t:.2} re f Q\n"));
                        if let Some(dl) = ser.data_labels.iter().find(|d| d.index == i) {
                            let lbl = dl.format.as_deref().map(|f| f.trim_matches('"')).map(str::to_string).unwrap_or_else(|| format!("{end:.2}"));
                            let lc = dl.color.as_deref().map(parse_rgb).unwrap_or((0.1, 0.12, 0.16));
                            draw_text(&mut s, "F2", 7.5, bx + (bw - 28.0).max(4.0), by + bar_t / 2.0 - 2.5, lc, &lbl);
                        }
                    } else {
                        let bx = px + i as f64 * band + (band - bar_t) / 2.0;
                        let by = py + ((start - min_val) / span).clamp(0.0, 1.0) * ph;
                        let bh = (((end - start) / span).max(0.0) * ph).min(py + ph - by);
                        s.push_str(&format!("q {r:.3} {g:.3} {b:.3} rg {bx:.2} {by:.2} {bar_t:.2} {bh:.2} re f Q\n"));
                    }
                } else if horizontal {
                    if let Some(dl) = ser.data_labels.iter().find(|d| d.index == i) {
                        let bx = px + ((end - min_val) / span).clamp(0.0, 1.0) * pw;
                        let by = py + ph - (i as f64 + 0.5) * band - 2.5;
                        let lbl = dl.format.as_deref().map(|f| f.trim_matches('"')).map(str::to_string).unwrap_or_else(|| format!("{end:.2}"));
                        draw_text(&mut s, "F1", 7.5, (bx - 36.0).max(px + 2.0), by, (0.2, 0.25, 0.35), &lbl);
                    }
                }
            }
            if horizontal {
                let ly = py + ph - (i as f64 + 0.5) * band - 3.0;
                draw_text(&mut s, "F1", 8.0, MARGIN, ly, (0.15, 0.2, 0.28), &truncate_text(&cat_lbl, 14));
            } else {
                let lx = px + i as f64 * band + 4.0;
                draw_text(&mut s, "F1", 7.5, lx, py - 14.0, (0.15, 0.2, 0.28), &truncate_text(&cat_lbl, 10));
            }
        }
    } else if !chart.series.is_empty() {
        // Line chart
        let n_pts = chart.series.iter().map(|ser| ser.values.len()).max().unwrap_or(1).max(1);
        let all_vals: Vec<f64> = chart.series.iter().flat_map(|ser| ser.values.iter().copied()).collect();
        let min_val = chart.value_axis.as_ref().and_then(|a| a.min).unwrap_or_else(|| all_vals.iter().copied().fold(f64::INFINITY, f64::min).min(0.0));
        let max_val = chart.value_axis.as_ref().and_then(|a| a.max).unwrap_or_else(|| all_vals.iter().copied().fold(f64::NEG_INFINITY, f64::max).max(1.0));
        let span = (max_val - min_val).max(1e-9);
        let palette = ["17365D", "C0504D", "4F81BD", "9BBB59", "8064A2"];

        for (si, ser) in chart.series.iter().enumerate() {
            if ser.values.is_empty() { continue; }
            let hex = ser.solid_fill.as_deref().unwrap_or(palette[si % palette.len()]);
            let (r, g, b) = parse_rgb(hex);
            s.push_str(&format!("q {r:.3} {g:.3} {b:.3} RG 1.8 w\n"));
            for (i, v) in ser.values.iter().enumerate() {
                let x = px + if n_pts > 1 { i as f64 / (n_pts - 1) as f64 * pw } else { pw / 2.0 };
                let y = py + ((v - min_val) / span).clamp(0.0, 1.0) * ph;
                if i == 0 { s.push_str(&format!("{x:.2} {y:.2} m ")); } else { s.push_str(&format!("{x:.2} {y:.2} l ")); }
            }
            s.push_str("S Q\n");
            let leg_y = py + ph + 10.0 - si as f64 * 10.0;
            draw_text(&mut s, "F1", 8.0, px + pw - 110.0, leg_y.max(py + 4.0), (r, g, b), &ser.title);
        }
        if let Some(cats) = chart.series.iter().find(|ser| !ser.categories.is_empty()).map(|ser| &ser.categories) {
            for (i, lbl) in cats.iter().enumerate() {
                let x = px + if n_pts > 1 { i as f64 / (n_pts - 1) as f64 * pw } else { pw / 2.0 };
                draw_text(&mut s, "F1", 7.0, x - 8.0, py - 14.0, (0.2, 0.25, 0.35), &truncate_text(lbl, 8));
            }
        }
    }

    doc.add_page(&s, f1, f2, pages_id);
}

impl Workbook {
    /// Render all sheets and attached charts to a self-contained PDF 1.4 byte vector.
    pub fn to_pdf_bytes(&self) -> Result<Vec<u8>> {
        let mut doc = PdfDoc::new();
        let catalog_id = doc.add_obj(Vec::new()); // placeholder
        let pages_id = doc.add_obj(Vec::new()); // placeholder
        let f1 = doc.add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>".to_vec());
        let f2 = doc.add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>".to_vec());

        for sheet in self.sheet_names() {
            render_sheet_pages(self, &sheet, &mut doc, f1, f2, pages_id)?;
            for chart in self.charts(&sheet)? { render_chart_page(&sheet, &chart, &mut doc, f1, f2, pages_id); }
        }
        if doc.page_ids.is_empty() { doc.add_page("", f1, f2, pages_id); }
        Ok(doc.finish(pages_id, catalog_id))
    }

    /// Write the rendered PDF 1.4 document to `path`.
    pub fn export_pdf(&self, path: impl AsRef<Path>) -> Result<()> {
        let bytes = self.to_pdf_bytes()?;
        fs::write(path, bytes)?;
        Ok(())
    }
}

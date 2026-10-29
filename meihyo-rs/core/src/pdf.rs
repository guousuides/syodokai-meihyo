//! `layout::Op` を PDF に書き出す。

use printpdf::{
    Color, Greyscale, IndirectFontRef, Line, LineDashPattern, Mm, PdfDocument, PdfLayerReference,
    Point, Pt, TextMatrix, TextRenderingMode,
};

use crate::data::Entry;
use crate::font::FONT_BYTES;
use crate::layout::{self, Op, BOLD_WIDTH_RATIO, PAGE_HEIGHT, PAGE_WIDTH, USE_BOLD};

/// 全員分を 1 つの PDF に（1 ページに 2 人）。
pub fn combined_pdf(entries: &[Entry]) -> Result<Vec<u8>, String> {
    let pages: Vec<Vec<Op>> = entries
        .chunks(2)
        .map(|pair| layout::page(&pair[0], pair.get(1), true))
        .collect();
    build("名票", &pages)
}

/// 1 人分の PDF。
pub fn individual_pdf(entry: &Entry) -> Result<Vec<u8>, String> {
    build(&entry.name, &[layout::page(entry, None, false)])
}

fn build(title: &str, pages: &[Vec<Op>]) -> Result<Vec<u8>, String> {
    let (w, h) = (Mm::from(Pt(PAGE_WIDTH)), Mm::from(Pt(PAGE_HEIGHT)));
    let (doc, first_page, first_layer) = PdfDocument::new(title, w, h, "名票");
    let font = doc
        .add_external_font(FONT_BYTES)
        .map_err(|e| format!("フォントの埋め込みに失敗しました: {e}"))?;

    for (i, ops) in pages.iter().enumerate() {
        let layer = if i == 0 {
            doc.get_page(first_page).get_layer(first_layer)
        } else {
            let (p, l) = doc.add_page(w, h, "名票");
            doc.get_page(p).get_layer(l)
        };
        for op in ops {
            draw(&layer, &font, op);
        }
    }
    doc.save_to_bytes().map_err(|e| format!("PDF の書き出しに失敗しました: {e}"))
}

fn draw(layer: &PdfLayerReference, font: &IndirectFontRef, op: &Op) {
    match op {
        Op::Glyph { ch, x, y, size, angle } => {
            let (sin, cos) = angle.unwrap_or(0.0).to_radians().sin_cos();
            // 回転後の座標系で (0, -size/4) ずらす（旧版の reportlab と同じ）
            let d = if angle.is_some() { size / 4.0 } else { 0.0 };
            let (ox, oy) = (x + d * sin, y - d * cos);
            text(layer, font, *size, [cos, sin, -sin, cos, ox, oy], &ch.to_string());
        }
        Op::Text { text: s, x, y, size } => {
            text(layer, font, *size, [1.0, 0.0, 0.0, 1.0, *x, *y], s);
        }
        Op::Line { x1, y1, x2, y2, width, gray, dash } => {
            layer.save_graphics_state();
            layer.set_outline_thickness(*width);
            layer.set_outline_color(Color::Greyscale(Greyscale::new(*gray, None)));
            if let Some((on, off)) = dash {
                layer.set_line_dash_pattern(LineDashPattern {
                    dash_1: Some(*on as i64),
                    gap_1: Some(*off as i64),
                    ..Default::default()
                });
            }
            let p = |x: f32, y: f32| (Point::new(Mm::from(Pt(x)), Mm::from(Pt(y))), false);
            layer.add_line(Line { points: vec![p(*x1, *y1), p(*x2, *y2)], is_closed: false });
            layer.restore_graphics_state();
        }
    }
}

fn text(layer: &PdfLayerReference, font: &IndirectFontRef, size: f32, m: [f32; 6], s: &str) {
    layer.save_graphics_state();
    if USE_BOLD {
        layer.set_outline_thickness(size * BOLD_WIDTH_RATIO);
        layer.set_outline_color(Color::Greyscale(Greyscale::new(0.0, None)));
    }
    layer.begin_text_section();
    layer.set_font(font, size);
    layer.set_text_rendering_mode(if USE_BOLD { TextRenderingMode::FillStroke } else { TextRenderingMode::Fill });
    layer.set_text_matrix(TextMatrix::Raw(m));
    layer.write_text(s, font);
    layer.end_text_section();
    layer.restore_graphics_state();
}

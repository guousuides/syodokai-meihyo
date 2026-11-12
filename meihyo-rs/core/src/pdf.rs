//! `layout::Op` を PDF に書き出す。

use printpdf::image_crate::{self, imageops::FilterType, DynamicImage, GenericImageView, Rgb, RgbImage};
use printpdf::{
    Color, Greyscale, Image, ImageTransform, IndirectFontRef, Line, LineDashPattern, Mm, PdfDocument, PdfLayerReference,
    Point, Pt, TextMatrix, TextRenderingMode,
};

use crate::adjust::Adjustments;
use crate::data::Entry;
use crate::font;
use crate::layout::{self, Op, BOLD_WIDTH_RATIO, PAGE_HEIGHT, PAGE_WIDTH, USE_BOLD};

/// 全員分を 1 つの PDF に。
/// 個人・合作は A4 縦に 2 人、新入生は A4 横に 3 人、法帖コピーは A4 縦に 1 人。
pub fn combined_pdf(entries: &[Entry], adj: &Adjustments) -> Result<Vec<u8>, String> {
    let kind = entries.first().map(|e| e.kind).unwrap_or_default();
    let mut size = (PAGE_WIDTH, PAGE_HEIGHT);
    let pages: Vec<Vec<Op>> = entries
        .chunks(layout::per_page(kind))
        .map(|group| {
            let (ops, w, h) = layout::print_page(group, adj);
            size = (w, h);
            ops
        })
        .collect();
    build("名票", &pages, size)
}

/// 1 人分の PDF。
pub fn individual_pdf(entry: &Entry, adj: &Adjustments) -> Result<Vec<u8>, String> {
    let (ops, w, h) = layout::individual_page(entry, adj);
    build(&entry.name, &[ops], (w, h))
}

fn build(title: &str, pages: &[Vec<Op>], size: (f32, f32)) -> Result<Vec<u8>, String> {
    let (w, h) = (Mm::from(Pt(size.0)), Mm::from(Pt(size.1)));
    let (doc, first_page, first_layer) = PdfDocument::new(title, w, h, "名票");
    // 0 番が同梱フォント、1 番以降が追加フォント（font::pick の番号と同じ）
    let fonts = font::all_fonts()
        .iter()
        .map(|f| {
            doc.add_external_font(f.bytes.as_slice())
                .map_err(|e| format!("フォント「{}」の埋め込みに失敗しました: {e}", f.name))
        })
        .collect::<Result<Vec<_>, _>>()?;

    for (i, ops) in pages.iter().enumerate() {
        let layer = if i == 0 {
            doc.get_page(first_page).get_layer(first_layer)
        } else {
            let (p, l) = doc.add_page(w, h, "名票");
            doc.get_page(p).get_layer(l)
        };
        for op in ops {
            if let Op::Image { path, x, y, w, h } = op {
                image(&layer, path, *x, *y, *w, *h)?;
            } else {
                draw(&layer, &fonts, op);
            }
        }
    }
    doc.save_to_bytes().map_err(|e| format!("PDF の書き出しに失敗しました: {e}"))
}

/// 写真の解像度の上限（長い辺の px）。A4 の高さで 300dpi 程度。
const MAX_IMAGE_PX: u32 = 3000;

fn image(layer: &PdfLayerReference, path: &std::path::Path, x: f32, y: f32, w: f32, h: f32) -> Result<(), String> {
    let img = image_crate::open(path).map_err(|e| format!("写真「{}」を読めませんでした: {e}", path.display()))?;
    let img = if img.width().max(img.height()) > MAX_IMAGE_PX { img.resize(MAX_IMAGE_PX, MAX_IMAGE_PX, FilterType::Lanczos3) } else { img };
    // 透明な部分は白にする
    let rgba = img.to_rgba8();
    let (pw, ph) = img.dimensions();
    let rgb = RgbImage::from_fn(pw, ph, |px, py| {
        let p = rgba.get_pixel(px, py).0;
        let a = p[3] as u32;
        let mix = |c: u8| ((c as u32 * a + 255 * (255 - a)) / 255) as u8;
        Rgb([mix(p[0]), mix(p[1]), mix(p[2])])
    });
    // dpi 72 なら 1px = 1pt。そこから枠の大きさへ拡大縮小
    Image::from_dynamic_image(&DynamicImage::ImageRgb8(rgb)).add_to_layer(
        layer.clone(),
        ImageTransform {
            translate_x: Some(Mm::from(Pt(x))),
            translate_y: Some(Mm::from(Pt(y))),
            scale_x: Some(w / pw as f32),
            scale_y: Some(h / ph as f32),
            dpi: Some(72.0),
            ..Default::default()
        },
    );
    Ok(())
}

fn font_for(fonts: &[IndirectFontRef], c: char) -> &IndirectFontRef {
    &fonts[font::pick(c).unwrap_or(0)]
}

fn draw(layer: &PdfLayerReference, fonts: &[IndirectFontRef], op: &Op) {
    match op {
        Op::Glyph { ch, x, y, size, angle, .. } => {
            let (sin, cos) = angle.unwrap_or(0.0).to_radians().sin_cos();
            // 回転後の座標系で (0, -size/4) ずらす（旧版の reportlab と同じ）
            let d = if angle.is_some() { size / 4.0 } else { 0.0 };
            let (ox, oy) = (x + d * sin, y - d * cos);
            text(layer, font_for(fonts, *ch), *size, [cos, sin, -sin, cos, ox, oy], &ch.to_string());
        }
        Op::Text { text: s, x, y, size } => {
            // フォントが変わるところで区切って、順に並べる
            let mut cx = *x;
            let mut run = String::new();
            let mut run_font = None;
            let chars: Vec<char> = s.chars().collect();
            for (i, &c) in chars.iter().enumerate() {
                let f = font::pick(c).unwrap_or(0);
                if run_font.is_some_and(|rf| rf != f) {
                    text(layer, &fonts[run_font.unwrap()], *size, [1.0, 0.0, 0.0, 1.0, cx, *y], &run);
                    cx += font::text_width(&run, *size);
                    run.clear();
                }
                run_font = Some(f);
                run.push(c);
                if i + 1 == chars.len() {
                    text(layer, &fonts[f], *size, [1.0, 0.0, 0.0, 1.0, cx, *y], &run);
                }
            }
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
        Op::Image { .. } => {}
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

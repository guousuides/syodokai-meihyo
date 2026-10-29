//! `layout::Op` を SVG に書き出す（画面プレビュー用）。
//! フォントは画面側で同梱フォントを `MeihyoFont` として読み込んでおく前提。

use std::fmt::Write;

use crate::data::Entry;
use crate::layout::{self, Op, BOLD_WIDTH_RATIO, HALF_WIDTH, PAGE_HEIGHT, USE_BOLD};

/// 1 人分の名票（A4 の左半分）を SVG で返す。
pub fn preview_svg(entry: &Entry) -> String {
    let h = PAGE_HEIGHT;
    let mut s = format!(
        r#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {HALF_WIDTH} {h}" font-family="MeihyoFont"><rect width="100%" height="100%" fill="white"/>"#
    );
    for op in layout::page(entry, None, false) {
        match op {
            Op::Glyph { ch, x, y, size, angle } => {
                let rot = angle.map(|a| format!(" rotate({})", -a)).unwrap_or_default();
                let dy = if angle.is_some() { size / 4.0 } else { 0.0 };
                let _ = write!(
                    s,
                    r#"<text transform="translate({x} {}){rot}" y="{dy}" font-size="{size}"{}>{}</text>"#,
                    h - y,
                    bold(size),
                    escape(&ch.to_string())
                );
            }
            Op::Text { text, x, y, size } => {
                let _ = write!(
                    s,
                    r#"<text x="{x}" y="{}" font-size="{size}"{} xml:space="preserve">{}</text>"#,
                    h - y,
                    bold(size),
                    escape(&text)
                );
            }
            Op::Line { x1, y1, x2, y2, width, gray, dash } => {
                let g = (gray * 255.0) as u8;
                let dash = dash.map(|(a, b)| format!(r#" stroke-dasharray="{a} {b}""#)).unwrap_or_default();
                let _ = write!(
                    s,
                    r#"<line x1="{x1}" y1="{}" x2="{x2}" y2="{}" stroke="rgb({g},{g},{g})" stroke-width="{width}"{dash}/>"#,
                    h - y1,
                    h - y2
                );
            }
        }
    }
    s.push_str("</svg>");
    s
}

fn bold(size: f32) -> String {
    if USE_BOLD {
        format!(r#" stroke="black" stroke-width="{}""#, size * BOLD_WIDTH_RATIO)
    } else {
        String::new()
    }
}

fn escape(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;")
}

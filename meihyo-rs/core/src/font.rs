//! 同梱フォント（IPAex明朝）。PDF にも画面表示にも同じものを使い、OS による差をなくす。

use std::sync::OnceLock;

pub static FONT_BYTES: &[u8] = include_bytes!("../../fonts/ipaexm.ttf");

fn face() -> &'static ttf_parser::Face<'static> {
    static FACE: OnceLock<ttf_parser::Face<'static>> = OnceLock::new();
    FACE.get_or_init(|| ttf_parser::Face::parse(FONT_BYTES, 0).expect("同梱フォントが壊れています"))
}

/// 横書き時の文字列幅（pt）。
pub fn text_width(text: &str, size: f32) -> f32 {
    let face = face();
    let units = face.units_per_em() as f32;
    text.chars()
        .map(|c| {
            face.glyph_index(c)
                .and_then(|g| face.glyph_hor_advance(g))
                .unwrap_or(face.units_per_em()) as f32
        })
        .sum::<f32>()
        * size
        / units
}

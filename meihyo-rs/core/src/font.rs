//! フォント。
//!
//! 基本は同梱の IPAex明朝。IPAex にない字（人名の異体字など）のために、
//! 追加フォント（フォールバック）を順番に試す。PDF でも画面でも同じ順番で探すので、
//! どの OS でも同じ字形になる。

use std::sync::{Arc, OnceLock, RwLock};

pub static FONT_BYTES: &[u8] = include_bytes!("../../fonts/ipaexm.ttf");
pub const BASE_FONT_NAME: &str = "IPAex明朝";

/// 追加フォント 1 つ。
#[derive(Clone)]
pub struct FontFile {
    pub name: String,
    pub bytes: Arc<Vec<u8>>,
}

struct Loaded {
    file: FontFile,
    face: ttf_parser::Face<'static>,
}

fn base() -> &'static ttf_parser::Face<'static> {
    static FACE: OnceLock<ttf_parser::Face<'static>> = OnceLock::new();
    FACE.get_or_init(|| ttf_parser::Face::parse(FONT_BYTES, 0).expect("同梱フォントが壊れています"))
}

fn fallbacks() -> &'static RwLock<Vec<Loaded>> {
    static F: OnceLock<RwLock<Vec<Loaded>>> = OnceLock::new();
    F.get_or_init(|| RwLock::new(Vec::new()))
}

/// 追加フォントを設定する（並び順が優先順）。
pub fn set_fallbacks(files: Vec<FontFile>) -> Result<(), String> {
    let mut loaded = Vec::new();
    for file in files {
        // Face は 'static な参照を要求するので、バイト列はプロセス終了まで保持する
        let bytes: &'static [u8] = Box::leak(file.bytes.as_slice().to_vec().into_boxed_slice());
        let face = ttf_parser::Face::parse(bytes, 0).map_err(|e| format!("{} を読めませんでした: {e}", file.name))?;
        loaded.push(Loaded { file, face });
    }
    *fallbacks().write().unwrap() = loaded;
    Ok(())
}

/// PDF に埋め込むフォント一覧（0 番が同梱フォント）。
pub fn all_fonts() -> Vec<FontFile> {
    let mut v = vec![FontFile { name: BASE_FONT_NAME.into(), bytes: Arc::new(FONT_BYTES.to_vec()) }];
    v.extend(fallbacks().read().unwrap().iter().map(|l| l.file.clone()));
    v
}

/// その文字を描くフォントの番号（0 = 同梱、1〜 = 追加フォント）。どれにもなければ None。
pub fn pick(c: char) -> Option<usize> {
    if base().glyph_index(c).is_some() {
        return Some(0);
    }
    fallbacks().read().unwrap().iter().position(|l| l.face.glyph_index(c).is_some()).map(|i| i + 1)
}

/// いずれかのフォントにその文字があるか。
pub fn has_glyph(c: char) -> bool {
    pick(c).is_some()
}

fn advance(c: char) -> f32 {
    let measure = |face: &ttf_parser::Face| {
        let units = face.units_per_em() as f32;
        face.glyph_index(c).and_then(|g| face.glyph_hor_advance(g)).map(|a| a as f32 / units)
    };
    match pick(c) {
        Some(0) | None => measure(base()),
        Some(i) => measure(&fallbacks().read().unwrap()[i - 1].face),
    }
    .unwrap_or(1.0)
}

/// 横書き時の文字列幅（pt）。
pub fn text_width(text: &str, size: f32) -> f32 {
    text.chars().map(advance).sum::<f32>() * size
}

/// 1 文字の送り幅（pt）。
pub fn char_width(c: char, size: f32) -> f32 {
    advance(c) * size
}

/// 文字サイズに対する (ベースラインから上の高さ, 下の深さ) の比率。字のマスを描くのに使う。
pub fn em_box_ratio() -> (f32, f32) {
    let face = base();
    let units = face.units_per_em() as f32;
    (face.ascender() as f32 / units, -face.descender() as f32 / units)
}

// ==========================================
// フォントファイルの調査（追加・おすすめ用）
// ==========================================

pub struct FontInfo {
    pub name: String,
    /// PDF に埋め込めない形式なら理由
    pub unsupported: Option<String>,
}

/// フォントファイルの名前と、使えるかどうかを調べる。
pub fn inspect(bytes: &[u8]) -> Result<FontInfo, String> {
    let face = ttf_parser::Face::parse(bytes, 0).map_err(|e| format!("フォントとして読めませんでした: {e}"))?;
    let unsupported = if face.tables().glyf.is_none() {
        Some("CFF 形式（PostScript アウトライン）の OTF は PDF に埋め込めません。TTF 版を使ってください。".into())
    } else if face.is_variable() {
        Some("可変フォント（Variable）は太さが正しく出ないことがあります。固定ウェイトの TTF を使ってください。".into())
    } else {
        None
    };
    Ok(FontInfo { name: font_name(&face), unsupported })
}

/// その文字を含むか（ファイルを開いて調べる）。
pub fn covers(bytes: &[u8], chars: &[char]) -> Vec<char> {
    match ttf_parser::Face::parse(bytes, 0) {
        Ok(face) => chars.iter().copied().filter(|c| face.glyph_index(*c).is_some()).collect(),
        Err(_) => Vec::new(),
    }
}

/// 日本語名があればそれを、なければ英語名を返す。
fn font_name(face: &ttf_parser::Face) -> String {
    use ttf_parser::name_id;
    let names: Vec<_> = face
        .names()
        .into_iter()
        .filter(|n| n.name_id == name_id::FULL_NAME || n.name_id == name_id::FAMILY)
        .collect();
    let japanese = names.iter().find(|n| n.language_id == 0x0411).and_then(|n| n.to_string());
    japanese
        .or_else(|| names.iter().find_map(|n| n.to_string()))
        .unwrap_or_else(|| "名前のないフォント".into())
}

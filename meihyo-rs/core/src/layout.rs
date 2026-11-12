//! 名票のレイアウト。描画内容を `Op` の列として組み立てる。
//! 座標系は PDF と同じ（単位 pt、左下原点）。PDF と画面表示の両方がこの結果を描く。
//!
//! 文字ごとの位置調整は `adjust::Adjustments` から読む。枠や欄の配置を直したいときは
//! このファイルの `draw_card` を書き換える。

use crate::adjust::{Adj, Adjustments, Field, LineStyle, Template};
use crate::data::{CardKind, Entry};
use crate::font;

use std::collections::HashMap;
use std::path::{Path, PathBuf};
use std::sync::Mutex;

// ==========================================
// 設定
// ==========================================

/// 擬似太字（輪郭をなぞって太く見せる）を使うか。
pub const USE_BOLD: bool = true;
/// 文字サイズに対する輪郭線の太さ。
pub const BOLD_WIDTH_RATIO: f32 = 0.05;

pub const PAGE_WIDTH: f32 = 595.2756;
pub const PAGE_HEIGHT: f32 = 841.8898;
pub const HALF_WIDTH: f32 = PAGE_WIDTH / 2.0;

/// 個人・合作の枠の配置（テンプレートから計算する）。
/// 欄の線と文字は枠の右上を基準に置くので、枠を広げると左のコメント欄が広がる。
struct Frame {
    /// 右端が x = 280 + ox になる横のずれ（左の名票）
    ox: f32,
    /// 枠の左端（ox からの距離）
    left: f32,
    bottom_y: f32,
    bottom_top: f32,
    top_y: f32,
    top_edge: f32,
    margin_y: f32,
}

impl Frame {
    fn new(t: &Template) -> Self {
        // 横方向: 各半分の中央に枠を置く
        let margin = (HALF_WIDTH - t.card_width) / 2.0;
        // 縦方向: 余白を 1:2:1 にする
        let margin_y = (PAGE_HEIGHT - t.top_height - t.bottom_height) / 4.0;
        let bottom_top = margin_y + t.bottom_height;
        let top_y = bottom_top + margin_y * 2.0;
        Frame { ox: margin + t.card_width - 280.0, left: 280.0 - t.card_width, bottom_y: margin_y, bottom_top, top_y, top_edge: top_y + t.top_height, margin_y }
    }

    /// 旧版の上段の座標（枠の上端 = 810）を実際の座標に。
    fn top(&self, y: f32) -> f32 {
        self.top_edge + y - 810.0
    }

    /// 旧版の下段の座標（枠の上端 = 210）を実際の座標に。
    fn bottom(&self, y: f32) -> f32 {
        self.bottom_top + y - 210.0
    }

    /// 上段の、学部学年と氏名を分ける線の高さ。
    fn mid(&self) -> f32 {
        self.top_edge - 290.0
    }
}

/// 行頭に来てはいけない文字（ぶら下げ対象）。
const LEADING_PROHIBITED: &[char] = &['。', '、', '」', '』', ')', '）', ']', '}'];

/// 各欄の文字サイズ・折り返し。
pub const BIG_SIZE: f32 = 18.0;
pub const FURIGANA_SIZE: f32 = 13.0;
pub const BODY_SIZE: f32 = 10.0;
pub const BODY_MAX_CHARS: usize = 55;
const BODY_LINE_SPACING: f32 = 20.0;
const SHAKUBUN_X: [f32; 3] = [152.0, 162.0, 172.0];
const COMMENT_X: [f32; 5] = [70.0, 80.0, 85.0, 95.0, 105.0];

// ==========================================
// 描画命令
// ==========================================

#[derive(Debug, Clone)]
pub enum Op {
    /// 1 文字。`angle` は反時計回りの角度（度）。回転時は回転後の座標系で (0, -size/4) にずらして描く。
    /// `cell` は調整前の位置（文字のマスの左下・ベースライン）。
    Glyph { ch: char, x: f32, y: f32, size: f32, angle: Option<f32>, cell: (f32, f32), field: Field },
    /// 横書きの 1 行。
    Text { text: String, x: f32, y: f32, size: f32 },
    Line { x1: f32, y1: f32, x2: f32, y2: f32, width: f32, gray: f32, dash: Option<(f32, f32)> },
    /// 画像（法帖コピーの写真）。(x, y) は左下、(w, h) は縦横比を保って枠に収めた大きさ。
    Image { path: PathBuf, x: f32, y: f32, w: f32, h: f32 },
}

// ==========================================
// 描画ヘルパー
// ==========================================

struct Painter<'a> {
    ops: Vec<Op>,
    adj: &'a Adjustments,
}

impl Painter<'_> {
    fn glyph(&mut self, ch: char, x: f32, y: f32, size: f32, field: Field, a: Adj) {
        let angle = self.adj.angle(&a, ch);
        self.ops.push(Op::Glyph { ch, x: x + a.x, y: y + a.y, size, angle, cell: (x, y), field });
    }

    /// 新入生の名票の縦書き（旧 newbie.py）。折り返し・ぶら下げ付き。
    /// `small_in_parens` なら（…）の中を `small` の大きさで、列の中央に寄せて描く（ふりがな用）。
    #[allow(clippy::too_many_arguments)]
    fn freshman_text(&mut self, text: &str, x: f32, y: f32, size: f32, small: f32, spacing: f32, max_chars: usize, line_spacing: f32, small_in_parens: bool) {
        let (mut cx, mut cy, mut count) = (x, y, 0usize);
        let mut in_parens = false;
        for ch in text.chars() {
            if ch == '\n' {
                cx -= line_spacing;
                cy = y;
                count = 0;
                continue;
            }
            if small_in_parens && ch == '（' {
                in_parens = true;
            }
            let fs = if in_parens { small } else { size };
            let overflow = count >= max_chars;
            let hanging = overflow && LEADING_PROHIBITED.contains(&ch);
            if overflow && !hanging {
                cx -= line_spacing;
                cy = y;
                count = 0;
            }
            let has_hanging = self.adj.tables.get(&Field::Hanging).is_some_and(|t| t.contains_key(&ch));
            let field = if hanging && has_hanging { Field::Hanging } else { Field::Freshman };
            let a = self.adj.get(field, ch);
            let dx = (size - fs) / 2.0; // 小さい字を列の中央へ
            let gy = if hanging { cy + fs * spacing } else { cy };
            self.glyph(ch, cx + dx, gy, fs, field, a);
            if hanging {
                cx -= line_spacing;
                cy = y;
                count = 0;
            } else {
                cy -= fs * spacing;
                count += 1;
            }
            if ch == '）' {
                in_parens = false;
            }
        }
    }

    /// 1 行の縦書き（折り返しなし）。
    fn vertical(&mut self, text: &str, x: f32, y: f32, size: f32, field: Field) {
        for (i, ch) in text.chars().enumerate() {
            let a = self.adj.get(field, ch);
            self.glyph(ch, x, y - i as f32 * size, size, field, a);
        }
    }

    /// 折り返し・ぶら下げ付きの縦書き。行は右から左へ進む。
    fn vertical_wrap(&mut self, text: &str, x: f32, y: f32, size: f32, max_chars: usize, line_spacing: f32) {
        let (mut cx, mut cy, mut count) = (x, y, 0usize);
        for ch in text.chars() {
            if ch == '\n' {
                cx -= line_spacing;
                cy = y;
                count = 0;
                continue;
            }
            let overflow = count >= max_chars;
            let hanging = overflow && LEADING_PROHIBITED.contains(&ch);
            if overflow && !hanging {
                cx -= line_spacing;
                cy = y;
                count = 0;
            }
            if hanging {
                // ぶら下げ: 前の行の末尾（1 マス上）に置く
                let has_own = self.adj.tables.get(&Field::Hanging).is_some_and(|t| t.contains_key(&ch));
                let field = if has_own { Field::Hanging } else { Field::Body };
                let a = self.adj.get(field, ch);
                self.glyph(ch, cx, cy + size, size, field, a);
                cx -= line_spacing;
                cy = y;
                count = 0;
            } else {
                let a = self.adj.get(Field::Body, ch);
                self.glyph(ch, cx, cy, size, Field::Body, a);
                cy -= size;
                count += 1;
            }
        }
    }

    /// 氏名とふりがな（同じ調整表を使う）。
    fn name(&mut self, name: &str, furigana: &str, x: f32, y: f32) {
        let mut y = y;
        for ch in name.chars() {
            let a = self.adj.get(Field::Name, ch);
            self.glyph(ch, x, y, BIG_SIZE, Field::Name, a);
            y -= BIG_SIZE;
        }
        if !name.is_empty() && !furigana.is_empty() {
            y -= 0.5;
        }
        for ch in furigana.chars() {
            let a = self.adj.get(Field::Name, ch);
            self.glyph(ch, x + 2.75, y, FURIGANA_SIZE, Field::Name, a);
            y -= FURIGANA_SIZE;
        }
    }

    fn horizontal_wrap(&mut self, text: &str, x: f32, y: f32, size: f32, max_chars: usize, centered: bool) {
        let line_height = (size * 1.2).floor();
        for (i, line) in wrap_lines(text, max_chars).into_iter().enumerate() {
            let dx = if centered { font::text_width(&line, size) / 2.0 } else { 0.0 };
            self.ops.push(Op::Text { text: line, x: x - dx, y: y - i as f32 * line_height, size });
        }
    }

    fn line(&mut self, x1: f32, y1: f32, x2: f32, y2: f32, width: f32, gray: f32, dash: Option<(f32, f32)>) {
        self.ops.push(Op::Line { x1, y1, x2, y2, width, gray, dash });
    }

    fn styled_line(&mut self, x1: f32, y1: f32, x2: f32, y2: f32, style: LineStyle) {
        self.line(x1, y1, x2, y2, style.width, style.gray, Some(style.dash));
    }

    fn solid_line(&mut self, x1: f32, y1: f32, x2: f32, y2: f32) {
        let frame = self.adj.template.frame;
        self.line(x1, y1, x2, y2, frame.width, frame.gray, None);
    }

    fn rect(&mut self, x: f32, y: f32, w: f32, h: f32) {
        self.solid_line(x, y, x + w, y);
        self.solid_line(x + w, y, x + w, y + h);
        self.solid_line(x + w, y + h, x, y + h);
        self.solid_line(x, y + h, x, y);
    }
}

/// 横書きの折り返し。改行コードと行頭禁則（1 文字だけ追い込む）に対応。
fn wrap_lines(text: &str, max_chars: usize) -> Vec<String> {
    let chars: Vec<char> = text.chars().collect();
    let mut lines = Vec::new();
    let mut start = 0;
    while start < chars.len() {
        let mut end = start + max_chars;
        if let Some(nl) = chars[start..end.min(chars.len())].iter().position(|&c| c == '\n') {
            lines.push(chars[start..start + nl].iter().collect());
            start += nl + 1;
            continue;
        }
        if end >= chars.len() {
            lines.push(chars[start..].iter().collect());
            break;
        }
        if LEADING_PROHIBITED.contains(&chars[end]) {
            end += 1;
        }
        lines.push(chars[start..end].iter().collect());
        start = end;
    }
    lines
}

/// 縦書き折り返し時に増える行数（0 なら 1 行に収まる）。
pub fn wrap_count(text: &str, max_chars: usize) -> usize {
    if text.is_empty() {
        return 0;
    }
    let chars: Vec<char> = text.chars().collect();
    let (mut lines, mut count) = (1, 0);
    for (i, &ch) in chars.iter().enumerate() {
        if ch == '\n' {
            lines += 1;
            count = 0;
            continue;
        }
        let overflow = count >= max_chars;
        let hanging = overflow && LEADING_PROHIBITED.contains(&ch);
        if overflow && !hanging {
            lines += 1;
            count = 0;
        }
        if hanging {
            if i < chars.len() - 1 {
                lines += 1;
                count = 0;
            }
        } else {
            count += 1;
        }
    }
    lines - 1
}

/// 行数に応じて開始 x を選ぶ（行が増えるほど右から書き始める）。
fn pick_x(options: &[f32], text: &str) -> f32 {
    let n = wrap_count(text, BODY_MAX_CHARS);
    options[n.min(options.len() - 1)]
}

/// 釈文が入りきる行数。
pub const SHAKUBUN_MAX_LINES: usize = SHAKUBUN_X.len();

// ==========================================
// 名票 1 枚
// ==========================================

/// 欄の高さの目安（はみ出し判定用・pt）。枠の上端からの距離は旧版の座標のまま。
pub const DEPARTMENT_YEAR_SPACE: f32 = 260.0;
pub fn name_space(t: &Template) -> f32 {
    t.top_height - 315.0
}
pub fn work_info_space(t: &Template) -> f32 {
    t.top_height - 30.0
}

/// 釈文・コメントの 1 行に、枠の高さの中で入る字数。
pub fn body_chars_fit(t: &Template) -> usize {
    (((t.top_height - 24.0) / BODY_SIZE) as usize).max(1)
}

/// コメントの最後の行が、枠の左端の内側に収まるか。
pub fn comment_fits(text: &str, t: &Template) -> bool {
    let n = wrap_count(text, BODY_MAX_CHARS);
    let start = COMMENT_X[n.min(COMMENT_X.len() - 1)];
    n < COMMENT_X.len() && start - n as f32 * BODY_LINE_SPACING >= Frame::new(t).left
}

/// 新入生の 1 列に、枠の高さの中で入る字数。`top` は枠の上端から書き始めまでの距離、`pitch` は 1 字の高さ。
pub fn freshman_chars_fit(t: &Template, top: f32, pitch: f32) -> usize {
    (((t.freshman_height - top) / pitch) as usize).max(1)
}

/// 新入生のコメントが入る行数（既定の枠で 7 行）。
pub fn freshman_comment_lines(t: &Template) -> usize {
    ((f_column(t, 0.0, 90.0) / 15.0).max(0.0) as usize) + 1
}

fn draw_card(p: &mut Painter, e: &Entry, ox: f32) {
    let t = p.adj.template;
    let f = Frame::new(&t);
    let left = f.left + ox;
    // 枠線
    p.rect(left, f.bottom_y, t.card_width, t.bottom_height);
    p.rect(left, f.top_y, t.card_width, t.top_height);
    for x in [120.0, 192.0, 236.0] {
        p.solid_line(x + ox, f.top_y, x + ox, f.top_edge);
    }
    p.solid_line(236.0 + ox, f.mid(), 280.0 + ox, f.mid());

    // 創作は下段を使わないので、切り取り用の点線を引く
    if !e.work_type.contains('臨') {
        let dash_y = f.bottom_top + f.margin_y + t.work_cut_offset;
        let start = left - (HALF_WIDTH - t.card_width) / 2.0;
        p.styled_line(start, dash_y, start + HALF_WIDTH, dash_y, t.work_cut);
    }

    p.vertical(&e.department_year, 250.0 + ox, f.top(780.0), BIG_SIZE, Field::DepartmentYear);
    p.name(&e.name, &e.furigana, 250.0 + ox, f.top(495.0));
    p.vertical(&e.work_info, 206.0 + ox, f.top(780.0), BIG_SIZE, Field::WorkInfo);

    let x = pick_x(&SHAKUBUN_X, &e.shakubun) + ox;
    p.vertical_wrap(&e.shakubun, x, f.top(786.0), BODY_SIZE, BODY_MAX_CHARS, BODY_LINE_SPACING);
    let x = pick_x(&COMMENT_X, &e.comment) + ox;
    p.vertical_wrap(&e.comment, x, f.top(786.0), BODY_SIZE, BODY_MAX_CHARS, BODY_LINE_SPACING);

    // 下段（臨書の解説欄）
    p.horizontal_wrap(&e.rinsho_kaisetsu, left + 5.0, f.bottom(170.0), 10.0, 25, false);
    p.horizontal_wrap(&e.work_info_exp, left + 130.0, f.bottom(190.0), 14.0, 25, true);
}

// ==========================================
// 法帖コピー（A4 縦に 1 人。旧 copybook_app.py）
// ==========================================

/// 文字の大きさ（旧版と同じ 26pt）
pub const COPYBOOK_SIZE: f32 = 26.0;
/// 釈文の 1 行の字数
pub const COPYBOOK_LINE_CHARS: usize = 30;
/// 釈文が学部学年・名前の列と重ならずに入る行数
pub const COPYBOOK_MAX_LINES: usize = 2;
/// 1 列（ページの高さ）に入る字数
pub const COPYBOOK_MAX_CHARS: usize = 31;
const CB_NAME_X: f32 = 25.0;
const CB_NAME_BOTTOM: f32 = 10.0;
const CB_INFO_X: f32 = 525.0;
const CB_INFO_Y: f32 = 775.0;
const CB_BODY_X: f32 = 100.0;
const CB_BODY_BOTTOM: f32 = 30.0;
const CB_LINE_SPACING: f32 = 34.0;
/// 写真を収める枠（中心と大きさ。縦 24.8cm）
const CB_IMAGE: [f32; 4] = [330.0, 421.0, 360.0, 703.0];

/// 画像の大きさ（px）。画面の再描画のたびに読まないように覚えておく。
pub fn image_size(path: &Path) -> Option<(u32, u32)> {
    static CACHE: Mutex<Option<HashMap<PathBuf, Option<(u32, u32)>>>> = Mutex::new(None);
    let mut cache = CACHE.lock().ok()?;
    let map = cache.get_or_insert_with(HashMap::new);
    *map.entry(path.to_path_buf()).or_insert_with(|| printpdf::image_crate::image_dimensions(path).ok())
}

/// 下端が `bottom` に来るときの 1 文字目の y。
fn cb_top(chars: usize, bottom: f32) -> f32 {
    bottom + chars.saturating_sub(1) as f32 * COPYBOOK_SIZE
}

impl Painter<'_> {
    /// 法帖コピーの釈文（旧版の折り返し。ぶら下げる字は次のマスに置いてから改行する）。
    fn copybook_wrap(&mut self, text: &str, x: f32, y: f32) {
        let size = COPYBOOK_SIZE;
        let (mut cx, mut cy, mut count) = (x, y, 0usize);
        for ch in text.chars() {
            if ch == '\n' {
                cx -= CB_LINE_SPACING;
                cy = y;
                count = 0;
                continue;
            }
            let overflow = count >= COPYBOOK_LINE_CHARS;
            let hanging = overflow && LEADING_PROHIBITED.contains(&ch);
            if overflow && !hanging {
                cx -= CB_LINE_SPACING;
                cy = y;
                count = 0;
            }
            let a = self.adj.get(Field::CopybookBody, ch);
            self.glyph(ch, cx, cy, size, Field::CopybookBody, a);
            if hanging {
                cx -= CB_LINE_SPACING;
                cy = y;
                count = 0;
            } else {
                cy -= size;
                count += 1;
            }
        }
    }
}

fn draw_copybook(p: &mut Painter, e: &Entry) {
    let [cx, cy, bw, bh] = CB_IMAGE;
    match e.image.as_ref().and_then(|path| image_size(path).map(|s| (path, s))) {
        Some((path, (pw, ph))) if pw > 0 && ph > 0 => {
            let scale = (bw / pw as f32).min(bh / ph as f32);
            let (w, h) = (pw as f32 * scale, ph as f32 * scale);
            p.ops.push(Op::Image { path: path.clone(), x: cx - w / 2.0, y: cy - h / 2.0, w, h });
        }
        _ => {
            // 写真がないときは、置く場所を薄い点線で示す
            let (x0, y0, x1, y1) = (cx - bw / 2.0, cy - bh / 2.0, cx + bw / 2.0, cy + bh / 2.0);
            for (a, b, c, d) in [(x0, y0, x1, y0), (x1, y0, x1, y1), (x1, y1, x0, y1), (x0, y1, x0, y0)] {
                p.line(a, b, c, d, 0.8, 0.6, Some((4.0, 4.0)));
            }
            let msg = if e.image_name.is_empty() { "写真なし".to_string() } else { format!("写真が見つかりません：{}", e.image_name) };
            let size = 12.0;
            p.ops.push(Op::Text { x: cx - font::text_width(&msg, size) / 2.0, text: msg, y: cy, size });
        }
    }
    let n = e.department_year.chars().count();
    p.vertical(&e.department_year, CB_NAME_X, cb_top(n, CB_NAME_BOTTOM), COPYBOOK_SIZE, Field::CopybookName);
    p.vertical(&e.work_info, CB_INFO_X, CB_INFO_Y, COPYBOOK_SIZE, Field::CopybookInfo);
    let longest = e.shakubun.split('\n').map(|l| l.chars().count()).max().unwrap_or(0).min(COPYBOOK_LINE_CHARS);
    p.copybook_wrap(&e.shakubun, CB_BODY_X, cb_top(longest, CB_BODY_BOTTOM));
}

// ==========================================
// 新入生の名票（A4 横に 3 人。旧 newbie.py）
// ==========================================

/// A4 横の大きさ（pt）
pub const LANDSCAPE_WIDTH: f32 = PAGE_HEIGHT;
pub const LANDSCAPE_HEIGHT: f32 = PAGE_WIDTH;
const F_SECTION_W: f32 = LANDSCAPE_WIDTH / 3.0;
/// 既定の枠の幅。各列はこの幅のときの左端からの距離で書いてある。
const F_BASE_W: f32 = 235.32;

/// 新入生の枠の左端（1 枚分の範囲の中央に置く）。
fn f_offset_x(t: &Template) -> f32 {
    (F_SECTION_W - t.freshman_width) / 2.0
}

/// 新入生の枠の (下端, 上端)。
fn f_y(t: &Template) -> (f32, f32) {
    let y = (LANDSCAPE_HEIGHT - t.freshman_height) / 2.0;
    (y, y + t.freshman_height)
}

/// 枠の右端を基準にした、列の x（枠を広げると左のコメント欄が広がる）。
fn f_column(t: &Template, rect_x: f32, x: f32) -> f32 {
    rect_x + t.freshman_width - F_BASE_W + x
}
/// 個人情報・作品名が 1 列に入る字数
pub const FRESHMAN_MAX_CHARS: usize = 20;
pub const FRESHMAN_COMMENT_MAX_CHARS: usize = 45;

/// 個人情報の列に書く文字列「学部学年　氏名（ふりがな）」。
pub fn freshman_personal(e: &Entry) -> String {
    format!("{}　{}{}", e.department_year, e.name, e.furigana)
}

fn draw_freshman(p: &mut Painter, e: &Entry, rect_x: f32) {
    let t = p.adj.template;
    let (start_y, top) = f_y(&t);
    p.rect(rect_x, start_y, t.freshman_width, t.freshman_height);
    p.freshman_text(&freshman_personal(e), f_column(&t, rect_x, 190.0), top - 30.0, 14.0, 10.0, 1.0, FRESHMAN_MAX_CHARS, 25.0, true);
    p.freshman_text(&e.work_name, f_column(&t, rect_x, 142.5), top - 60.0, 14.0, 14.0, 1.0, FRESHMAN_MAX_CHARS, 25.0, false);
    p.freshman_text(&e.comment, f_column(&t, rect_x, 90.0), top - 20.0, 10.0, 10.0, 1.1, FRESHMAN_COMMENT_MAX_CHARS, 15.0, false);
}

/// 名票 1 枚を描く範囲の大きさ（pt）。個人・合作は A4 縦の半分、新入生は A4 横の 3 分の 1。
pub fn card_size(kind: CardKind) -> (f32, f32) {
    match kind {
        CardKind::Freshman => (F_SECTION_W, LANDSCAPE_HEIGHT),
        CardKind::Copybook => (PAGE_WIDTH, PAGE_HEIGHT),
        _ => (HALF_WIDTH, PAGE_HEIGHT),
    }
}

/// 印刷 1 ページに並ぶ人数。
pub fn per_page(kind: CardKind) -> usize {
    match kind {
        CardKind::Freshman => 3,
        CardKind::Copybook => 1,
        _ => 2,
    }
}

/// 印刷 1 ページ分（`entries` は 1 ページに並ぶ人。最大 `per_page` 人）。描画命令とページの大きさを返す。
pub fn print_page(entries: &[Entry], adj: &Adjustments) -> (Vec<Op>, f32, f32) {
    let Some(first) = entries.first() else { return (Vec::new(), PAGE_WIDTH, PAGE_HEIGHT) };
    if first.is_copybook() {
        return individual_page(first, adj);
    }
    if !first.is_freshman() {
        return (page(first, entries.get(1), true, adj), PAGE_WIDTH, PAGE_HEIGHT);
    }
    let mut p = Painter { ops: Vec::new(), adj };
    for (i, e) in entries.iter().take(3).enumerate() {
        draw_freshman(&mut p, e, F_SECTION_W * i as f32 + f_offset_x(&adj.template));
    }
    // 切り取り用の区切り線
    for j in 0..entries.len().min(3).saturating_sub(1) {
        let x = F_SECTION_W * (j + 1) as f32 + adj.template.cut_offset;
        p.styled_line(x, 0.0, x, LANDSCAPE_HEIGHT, adj.template.cut);
    }
    (p.ops, LANDSCAPE_WIDTH, LANDSCAPE_HEIGHT)
}

/// 1 人 1 ファイルのときの 1 ページ（新入生は A4 横の中央に 1 枚）。
pub fn individual_page(e: &Entry, adj: &Adjustments) -> (Vec<Op>, f32, f32) {
    if e.is_copybook() {
        let mut p = Painter { ops: Vec::new(), adj };
        draw_copybook(&mut p, e);
        return (p.ops, PAGE_WIDTH, PAGE_HEIGHT);
    }
    if !e.is_freshman() {
        return (page(e, None, false, adj), PAGE_WIDTH, PAGE_HEIGHT);
    }
    let mut p = Painter { ops: Vec::new(), adj };
    draw_freshman(&mut p, e, (LANDSCAPE_WIDTH - adj.template.freshman_width) / 2.0);
    (p.ops, LANDSCAPE_WIDTH, LANDSCAPE_HEIGHT)
}

/// 名票の欄（直接入力モードで、押した場所からどの欄かを決めるのに使う）。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Region {
    DepartmentYear,
    Name,
    WorkInfo,
    Shakubun,
    Comment,
    /// 下段の法帖名（作者名・作品名から自動で入る）
    Bottom,
}

impl Region {
    /// Tab で移る順（右の列から左へ、名票を書く順）
    pub const ORDER: [Region; 5] = [Region::DepartmentYear, Region::Name, Region::WorkInfo, Region::Shakubun, Region::Comment];
    /// 新入生の名票は 個人情報（Name）・作品名（WorkInfo）・コメントの 3 つ
    pub const FRESHMAN_ORDER: [Region; 3] = [Region::Name, Region::WorkInfo, Region::Comment];
    /// 法帖コピーは 作品情報（右端）・釈文・学部学年名前（左端）
    pub const COPYBOOK_ORDER: [Region; 3] = [Region::WorkInfo, Region::Shakubun, Region::Name];

    pub fn order(kind: CardKind) -> &'static [Region] {
        match kind {
            CardKind::Freshman => &Self::FRESHMAN_ORDER,
            CardKind::Copybook => &Self::COPYBOOK_ORDER,
            _ => &Self::ORDER,
        }
    }

    pub fn label(self) -> &'static str {
        match self {
            Region::DepartmentYear => "学部・学年",
            Region::Name => "氏名・ふりがな",
            Region::WorkInfo => "作品情報",
            Region::Shakubun => "釈文",
            Region::Comment => "コメント",
            Region::Bottom => "法帖名",
        }
    }
}

/// 1 人分の名票（`page(entry, None, ..)` で描く左側）の各欄の範囲。(欄, [左, 下, 右, 上]) pt。
pub fn regions(kind: CardKind, adj: &Adjustments) -> Vec<(Region, [f32; 4])> {
    let t = &adj.template;
    if kind == CardKind::Copybook {
        let (left, right) = (CB_IMAGE[0] - CB_IMAGE[2] / 2.0, CB_IMAGE[0] + CB_IMAGE[2] / 2.0);
        return vec![
            (Region::WorkInfo, [right, 0.0, PAGE_WIDTH, PAGE_HEIGHT]),
            (Region::Shakubun, [CB_NAME_X + COPYBOOK_SIZE + 4.0, 0.0, left, PAGE_HEIGHT]),
            (Region::Name, [0.0, 0.0, CB_NAME_X + COPYBOOK_SIZE + 4.0, PAGE_HEIGHT]),
        ];
    }
    if kind == CardKind::Freshman {
        let x = f_offset_x(t);
        let (start_y, top) = f_y(t);
        let (work, name) = (f_column(t, x, 120.0), f_column(t, x, 170.0));
        return vec![
            (Region::Name, [name, start_y, x + t.freshman_width, top]),
            (Region::WorkInfo, [work, start_y, name, top]),
            (Region::Comment, [x, start_y, work, top]),
        ];
    }
    let f = Frame::new(t);
    let ox = f.ox;
    let (top, mid) = (f.top_edge, f.mid());
    vec![
        (Region::DepartmentYear, [236.0 + ox, mid, 280.0 + ox, top]),
        (Region::Name, [236.0 + ox, f.top_y, 280.0 + ox, mid]),
        (Region::WorkInfo, [192.0 + ox, f.top_y, 236.0 + ox, top]),
        (Region::Shakubun, [120.0 + ox, f.top_y, 192.0 + ox, top]),
        (Region::Comment, [f.left + ox, f.top_y, 120.0 + ox, top]),
        (Region::Bottom, [f.left + ox, f.bottom_y, 280.0 + ox, f.bottom_top]),
    ]
}

/// 欄の 1 文字目のマス（左下・ベースライン）と文字サイズ。空の欄にカーソルを出すのに使う。
pub fn region_start(kind: CardKind, region: Region, adj: &Adjustments) -> (f32, f32, f32) {
    let t = &adj.template;
    if kind == CardKind::Copybook {
        return match region {
            Region::WorkInfo => (CB_INFO_X, CB_INFO_Y, COPYBOOK_SIZE),
            Region::Shakubun => (CB_BODY_X, CB_BODY_BOTTOM, COPYBOOK_SIZE),
            _ => (CB_NAME_X, CB_NAME_BOTTOM, COPYBOOK_SIZE),
        };
    }
    if kind == CardKind::Freshman {
        let x = f_offset_x(t);
        let (_, top) = f_y(t);
        return match region {
            Region::WorkInfo => (f_column(t, x, 142.5), top - 60.0, 14.0),
            Region::Comment => (f_column(t, x, 90.0), top - 20.0, 10.0),
            _ => (f_column(t, x, 190.0), top - 30.0, 14.0),
        };
    }
    let f = Frame::new(t);
    let ox = f.ox;
    match region {
        Region::DepartmentYear => (250.0 + ox, f.top(780.0), BIG_SIZE),
        Region::Name => (250.0 + ox, f.top(495.0), BIG_SIZE),
        Region::WorkInfo => (206.0 + ox, f.top(780.0), BIG_SIZE),
        Region::Shakubun => (SHAKUBUN_X[0] + ox, f.top(786.0), BODY_SIZE),
        Region::Comment => (COMMENT_X[0] + ox, f.top(786.0), BODY_SIZE),
        Region::Bottom => (f.left + ox + 130.0, f.bottom(190.0), 14.0),
    }
}

/// 1 ページ分の描画命令。`right` が None なら左側だけ（個別出力）。
/// 新入生の名票は `card_size` の範囲に 1 枚だけ描く（`right`・`with_center_line` は使わない）。
pub fn page(left: &Entry, right: Option<&Entry>, with_center_line: bool, adj: &Adjustments) -> Vec<Op> {
    if left.is_copybook() {
        return individual_page(left, adj).0;
    }
    let mut p = Painter { ops: Vec::new(), adj };
    if left.is_freshman() {
        draw_freshman(&mut p, left, f_offset_x(&adj.template));
        return p.ops;
    }
    let ox = Frame::new(&adj.template).ox;
    draw_card(&mut p, left, ox);
    if let Some(r) = right {
        draw_card(&mut p, r, ox + HALF_WIDTH);
    }
    if with_center_line {
        let x = HALF_WIDTH + adj.template.cut_offset;
        p.styled_line(x, 0.0, x, PAGE_HEIGHT, adj.template.cut);
    }
    p.ops
}

/// 文字調整画面用: 1 つの欄だけを、原点 (0, 0) から下へ縦書きした描画命令。
/// 「氏名・ふりがな」は `／` の後ろをふりがなとして描く。
/// 「行末のぶら下げ」は 4 文字で折り返して、5 文字目以降の句読点をぶら下げる。
pub fn field_sample(field: Field, text: &str, adj: &Adjustments) -> Vec<Op> {
    let mut p = Painter { ops: Vec::new(), adj };
    match field {
        Field::DepartmentYear | Field::WorkInfo => p.vertical(text, 0.0, 0.0, BIG_SIZE, field),
        Field::Name => {
            let (name, furi) = text.split_once('／').unwrap_or((text, ""));
            p.name(name, furi, 0.0, 0.0);
        }
        Field::Body => p.vertical_wrap(text, 0.0, 0.0, BODY_SIZE, BODY_MAX_CHARS, BODY_LINE_SPACING),
        Field::Hanging => p.vertical_wrap(text, 0.0, 0.0, BODY_SIZE, 4, BODY_LINE_SPACING),
        Field::CopybookName | Field::CopybookInfo => p.vertical(text, 0.0, 0.0, COPYBOOK_SIZE, field),
        Field::CopybookBody => p.copybook_wrap(text, 0.0, 0.0),
        Field::Freshman => p.freshman_text(text, 0.0, 0.0, 14.0, 10.0, 1.0, FRESHMAN_MAX_CHARS, 25.0, true),
    }
    p.ops
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn wrap_with_hanging() {
        assert_eq!(wrap_lines("あいう。え", 3), vec!["あいう。", "え"]);
        assert_eq!(wrap_lines("あ\nいう", 5), vec!["あ", "いう"]);
        assert_eq!(wrap_count("あいうえ", 2), 1);
        assert_eq!(wrap_count("あい。", 2), 0);
    }

    #[test]
    fn hanging_uses_own_table() {
        let ops = field_sample(Field::Hanging, "あいうえ。", &Adjustments::default());
        let Op::Glyph { field, cell, .. } = ops.last().unwrap() else { panic!() };
        assert_eq!(*field, Field::Hanging);
        assert_eq!(*cell, (0.0, -3.0 * BODY_SIZE)); // 4 文字目と同じマスに重ね、調整値で下へずらす
    }
}

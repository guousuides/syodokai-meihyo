//! 名票のレイアウト。描画内容を `Op` の列として組み立てる。
//! 座標系は PDF と同じ（単位 pt、左下原点）。PDF と画面表示の両方がこの結果を描く。
//!
//! 文字ごとの位置調整は `adjust::Adjustments` から読む。枠や欄の配置を直したいときは
//! このファイルの `draw_card` を書き換える。

use crate::adjust::{Adj, Adjustments, Field};
use crate::data::{CardKind, Entry};
use crate::font;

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

const CARD_WIDTH: f32 = 260.0;
const TOP_HEIGHT: f32 = 580.0;
const BOTTOM_HEIGHT: f32 = 190.0;
/// 横方向: 各半分の中央に枠を置く。
const MARGIN: f32 = (HALF_WIDTH - CARD_WIDTH) / 2.0;
pub const OFFSET_LEFT: f32 = MARGIN - 20.0;
pub const OFFSET_RIGHT: f32 = HALF_WIDTH + MARGIN - 20.0;
/// 縦方向: 余白を 1:2:1 にする。
const MARGIN_Y_UNIT: f32 = (PAGE_HEIGHT - TOP_HEIGHT - BOTTOM_HEIGHT) / 4.0;
const BOTTOM_Y: f32 = MARGIN_Y_UNIT;
const TOP_Y: f32 = BOTTOM_Y + BOTTOM_HEIGHT + MARGIN_Y_UNIT * 2.0;
const DY_BOTTOM: f32 = BOTTOM_Y - 20.0;
const DY_TOP: f32 = TOP_Y - 230.0;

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

    fn rect(&mut self, x: f32, y: f32, w: f32, h: f32) {
        self.line(x, y, x + w, y, 1.0, 0.0, None);
        self.line(x + w, y, x + w, y + h, 1.0, 0.0, None);
        self.line(x + w, y + h, x, y + h, 1.0, 0.0, None);
        self.line(x, y + h, x, y, 1.0, 0.0, None);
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

/// 釈文・コメントが入りきる行数。
pub const SHAKUBUN_MAX_LINES: usize = SHAKUBUN_X.len();
pub const COMMENT_MAX_LINES: usize = COMMENT_X.len();

// ==========================================
// 名票 1 枚
// ==========================================

fn top(y: f32) -> f32 {
    y + DY_TOP
}
fn bottom(y: f32) -> f32 {
    y + DY_BOTTOM
}

/// 欄の高さの目安（はみ出し判定用・pt）。
pub const DEPARTMENT_YEAR_SPACE: f32 = 260.0;
pub const NAME_SPACE: f32 = 265.0;
pub const WORK_INFO_SPACE: f32 = 550.0;

fn draw_card(p: &mut Painter, e: &Entry, ox: f32) {
    // 枠線
    p.rect(20.0 + ox, BOTTOM_Y, CARD_WIDTH, BOTTOM_HEIGHT);
    p.rect(20.0 + ox, TOP_Y, CARD_WIDTH, TOP_HEIGHT);
    for x in [120.0, 192.0, 236.0] {
        p.line(x + ox, TOP_Y, x + ox, TOP_Y + TOP_HEIGHT, 1.0, 0.0, None);
    }
    p.line(236.0 + ox, TOP_Y + 290.0, 280.0 + ox, TOP_Y + 290.0, 1.0, 0.0, None);

    // 創作は下段を使わないので、切り取り用の点線を引く
    if !e.work_type.contains('臨') {
        let dash_y = BOTTOM_Y + BOTTOM_HEIGHT + MARGIN_Y_UNIT;
        let start = 20.0 + ox - MARGIN;
        p.line(start, dash_y, start + HALF_WIDTH, dash_y, 0.3, 0.0, Some((1.0, 5.0)));
    }

    p.vertical(&e.department_year, 250.0 + ox, top(780.0), BIG_SIZE, Field::DepartmentYear);
    p.name(&e.name, &e.furigana, 250.0 + ox, top(495.0));
    p.vertical(&e.work_info, 206.0 + ox, top(780.0), BIG_SIZE, Field::WorkInfo);

    let x = pick_x(&SHAKUBUN_X, &e.shakubun) + ox;
    p.vertical_wrap(&e.shakubun, x, top(786.0), BODY_SIZE, BODY_MAX_CHARS, BODY_LINE_SPACING);
    let x = pick_x(&COMMENT_X, &e.comment) + ox;
    p.vertical_wrap(&e.comment, x, top(786.0), BODY_SIZE, BODY_MAX_CHARS, BODY_LINE_SPACING);

    // 下段（臨書の解説欄）
    p.horizontal_wrap(&e.rinsho_kaisetsu, 25.0 + ox, bottom(170.0), 10.0, 25, false);
    p.horizontal_wrap(&e.work_info_exp, 150.0 + ox, bottom(190.0), 14.0, 25, true);
}

// ==========================================
// 新入生の名票（A4 横に 3 人。旧 newbie.py）
// ==========================================

/// A4 横の大きさ（pt）
pub const LANDSCAPE_WIDTH: f32 = PAGE_HEIGHT;
pub const LANDSCAPE_HEIGHT: f32 = PAGE_WIDTH;
const F_SECTION_W: f32 = LANDSCAPE_WIDTH / 3.0;
const F_RECT_W: f32 = 235.32;
const F_RECT_H: f32 = 511.5;
const F_OFFSET_X: f32 = (F_SECTION_W - F_RECT_W) / 2.0;
const F_START_Y: f32 = (LANDSCAPE_HEIGHT - F_RECT_H) / 2.0;
const F_TOP: f32 = F_START_Y + F_RECT_H;
/// 個人情報・作品名が 1 列に入る字数
pub const FRESHMAN_MAX_CHARS: usize = 20;
pub const FRESHMAN_COMMENT_MAX_CHARS: usize = 45;
/// コメントが入る行数（x=90 から 15pt ずつ左へ、枠の左端まで）
pub const FRESHMAN_COMMENT_MAX_LINES: usize = 7;

/// 個人情報の列に書く文字列「学部学年　氏名（ふりがな）」。
pub fn freshman_personal(e: &Entry) -> String {
    format!("{}　{}{}", e.department_year, e.name, e.furigana)
}

fn draw_freshman(p: &mut Painter, e: &Entry, rect_x: f32) {
    p.rect(rect_x, F_START_Y, F_RECT_W, F_RECT_H);
    p.freshman_text(&freshman_personal(e), rect_x + 190.0, F_TOP - 30.0, 14.0, 10.0, 1.0, FRESHMAN_MAX_CHARS, 25.0, true);
    p.freshman_text(&e.work_name, rect_x + 142.5, F_TOP - 60.0, 14.0, 14.0, 1.0, FRESHMAN_MAX_CHARS, 25.0, false);
    p.freshman_text(&e.comment, rect_x + 90.0, F_TOP - 20.0, 10.0, 10.0, 1.1, FRESHMAN_COMMENT_MAX_CHARS, 15.0, false);
}

/// 名票 1 枚を描く範囲の大きさ（pt）。個人・合作は A4 縦の半分、新入生は A4 横の 3 分の 1。
pub fn card_size(kind: CardKind) -> (f32, f32) {
    match kind {
        CardKind::Freshman => (F_SECTION_W, LANDSCAPE_HEIGHT),
        _ => (HALF_WIDTH, PAGE_HEIGHT),
    }
}

/// 印刷 1 ページに並ぶ人数。
pub fn per_page(kind: CardKind) -> usize {
    if kind == CardKind::Freshman { 3 } else { 2 }
}

/// 印刷 1 ページ分（`entries` は 1 ページに並ぶ人。最大 `per_page` 人）。描画命令とページの大きさを返す。
pub fn print_page(entries: &[Entry], adj: &Adjustments) -> (Vec<Op>, f32, f32) {
    let Some(first) = entries.first() else { return (Vec::new(), PAGE_WIDTH, PAGE_HEIGHT) };
    if !first.is_freshman() {
        return (page(first, entries.get(1), true, adj), PAGE_WIDTH, PAGE_HEIGHT);
    }
    let mut p = Painter { ops: Vec::new(), adj };
    for (i, e) in entries.iter().take(3).enumerate() {
        draw_freshman(&mut p, e, F_SECTION_W * i as f32 + F_OFFSET_X);
    }
    // 切り取り用の区切り線
    for j in 0..entries.len().min(3).saturating_sub(1) {
        let x = F_SECTION_W * (j + 1) as f32;
        p.line(x, 0.0, x, LANDSCAPE_HEIGHT, 0.5, 0.5, Some((2.0, 4.0)));
    }
    (p.ops, LANDSCAPE_WIDTH, LANDSCAPE_HEIGHT)
}

/// 1 人 1 ファイルのときの 1 ページ（新入生は A4 横の中央に 1 枚）。
pub fn individual_page(e: &Entry, adj: &Adjustments) -> (Vec<Op>, f32, f32) {
    if !e.is_freshman() {
        return (page(e, None, false, adj), PAGE_WIDTH, PAGE_HEIGHT);
    }
    let mut p = Painter { ops: Vec::new(), adj };
    draw_freshman(&mut p, e, (LANDSCAPE_WIDTH - F_RECT_W) / 2.0);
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

    pub fn order(kind: CardKind) -> &'static [Region] {
        if kind == CardKind::Freshman { &Self::FRESHMAN_ORDER } else { &Self::ORDER }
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
pub fn regions(kind: CardKind) -> Vec<(Region, [f32; 4])> {
    if kind == CardKind::Freshman {
        let x = F_OFFSET_X;
        return vec![
            (Region::Name, [x + 170.0, F_START_Y, x + F_RECT_W, F_TOP]),
            (Region::WorkInfo, [x + 120.0, F_START_Y, x + 170.0, F_TOP]),
            (Region::Comment, [x, F_START_Y, x + 120.0, F_TOP]),
        ];
    }
    let ox = OFFSET_LEFT;
    let (top, mid, bottom_top) = (TOP_Y + TOP_HEIGHT, TOP_Y + 290.0, BOTTOM_Y + BOTTOM_HEIGHT);
    vec![
        (Region::DepartmentYear, [236.0 + ox, mid, 280.0 + ox, top]),
        (Region::Name, [236.0 + ox, TOP_Y, 280.0 + ox, mid]),
        (Region::WorkInfo, [192.0 + ox, TOP_Y, 236.0 + ox, top]),
        (Region::Shakubun, [120.0 + ox, TOP_Y, 192.0 + ox, top]),
        (Region::Comment, [20.0 + ox, TOP_Y, 120.0 + ox, top]),
        (Region::Bottom, [20.0 + ox, BOTTOM_Y, 280.0 + ox, bottom_top]),
    ]
}

/// 欄の 1 文字目のマス（左下・ベースライン）と文字サイズ。空の欄にカーソルを出すのに使う。
pub fn region_start(kind: CardKind, region: Region) -> (f32, f32, f32) {
    if kind == CardKind::Freshman {
        let x = F_OFFSET_X;
        return match region {
            Region::WorkInfo => (x + 142.5, F_TOP - 60.0, 14.0),
            Region::Comment => (x + 90.0, F_TOP - 20.0, 10.0),
            _ => (x + 190.0, F_TOP - 30.0, 14.0),
        };
    }
    let ox = OFFSET_LEFT;
    match region {
        Region::DepartmentYear => (250.0 + ox, top(780.0), BIG_SIZE),
        Region::Name => (250.0 + ox, top(495.0), BIG_SIZE),
        Region::WorkInfo => (206.0 + ox, top(780.0), BIG_SIZE),
        Region::Shakubun => (SHAKUBUN_X[0] + ox, top(786.0), BODY_SIZE),
        Region::Comment => (COMMENT_X[0] + ox, top(786.0), BODY_SIZE),
        Region::Bottom => (150.0 + ox, bottom(190.0), 14.0),
    }
}

/// 1 ページ分の描画命令。`right` が None なら左側だけ（個別出力）。
/// 新入生の名票は `card_size` の範囲に 1 枚だけ描く（`right`・`with_center_line` は使わない）。
pub fn page(left: &Entry, right: Option<&Entry>, with_center_line: bool, adj: &Adjustments) -> Vec<Op> {
    let mut p = Painter { ops: Vec::new(), adj };
    if left.is_freshman() {
        draw_freshman(&mut p, left, F_OFFSET_X);
        return p.ops;
    }
    draw_card(&mut p, left, OFFSET_LEFT);
    if let Some(r) = right {
        draw_card(&mut p, r, OFFSET_RIGHT);
    }
    if with_center_line {
        p.line(HALF_WIDTH, 0.0, HALF_WIDTH, PAGE_HEIGHT, 0.5, 0.5, Some((2.0, 4.0)));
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

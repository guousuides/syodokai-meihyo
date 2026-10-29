//! 名票のレイアウト。描画内容を `Op` の列として組み立てる。
//! 座標系は PDF と同じ（単位 pt、左下原点）。PDF と SVG の両方がこの結果を描く。
//!
//! 位置の微調整（ADJUSTMENTS 系）は旧 Python 版の値をそのまま引き継いでいる。
//! 配置を直したいときはこのファイルの定数を書き換える。

use std::collections::HashMap;
use std::sync::OnceLock;

use crate::data::Entry;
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

/// 縦書き時に 90° 回して描く文字。
const ROTATED_BASE: &str = "()（）[]{}「」『』ー-→←↑↓＜＞〈〉～!:";

// ==========================================
// 描画命令
// ==========================================

#[derive(Debug, Clone)]
pub enum Op {
    /// 1 文字。`angle` は反時計回りの角度（度）。回転時は回転後の座標系で (0, -size/4) にずらして描く。
    Glyph { ch: char, x: f32, y: f32, size: f32, angle: Option<f32> },
    /// 横書きの 1 行。
    Text { text: String, x: f32, y: f32, size: f32 },
    Line { x1: f32, y1: f32, x2: f32, y2: f32, width: f32, gray: f32, dash: Option<(f32, f32)> },
}

#[derive(Clone, Copy, Default)]
struct Adj {
    x: f32,
    y: f32,
    angle: Option<f32>,
}

type Table = HashMap<char, Adj>;

fn table(pairs: &[(&str, f32, f32)]) -> Table {
    let mut t = Table::new();
    for &(chars, x, y) in pairs {
        for c in chars.chars() {
            t.insert(c, Adj { x, y, angle: None });
        }
    }
    t
}

const SMALL_KANA: &str = "っゃゅょぁぃぅぇ";
const LATIN: &str = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ";
const FW_LATIN: &str = "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ";

struct Tables {
    hanging: Table,
    punctuation: Table,
    work_info: Table,
    name: Table,
    department_year: Table,
    rotated: Vec<char>,
}

fn tables() -> &'static Tables {
    static T: OnceLock<Tables> = OnceLock::new();
    T.get_or_init(|| {
        let hanging = table(&[
            ("。、", 8.0, -2.0),
            ("」", 3.0, -5.0),
            ("』)", 2.0, -5.0),
            ("）]}", 4.0, 0.0),
        ]);
        let punctuation = table(&[
            ("。、，", 7.0, 5.0),
            (SMALL_KANA, 1.0, 0.0),
            ("ぉ", 1.0, 0.0),
            ("ー～", 4.0, 8.0),
            ("(", 4.5, 10.0),
            (")", 4.5, 3.0),
            ("（", 4.0, 12.5),
            ("）", 4.0, 7.5),
            ("[]{}『』", 3.0, -5.0),
            ("「", 5.0, 12.0),
            ("」", 3.0, 4.0),
            ("→←↑↓", 11.5, 8.0),
            (LATIN, 4.0, 7.0),
            ("0123456789!", 2.5, 0.0),
            (FW_LATIN, 3.5, 9.0),
            (":-", 5.0, 2.0),
        ]);
        let work_name = table(&[
            ("。、", 5.0, 3.0),
            (SMALL_KANA, 1.0, 0.0),
            ("ぉ", 0.5, 0.0),
            ("ー", 7.0, 15.0),
            ("(", 9.5, 8.0),
            (")", 9.5, 2.0),
            ("（", 9.5, 10.0),
            ("）", 9.5, 6.0),
            ("[]{}", 2.0, -3.0),
            ("「", 0.0, 0.0),
            ("」", 9.0, 4.0),
            ("『", 8.0, 15.0),
            ("』", 5.0, 14.0),
            ("-", 10.0, 4.0),
            ("→←↑↓", 9.5, 6.0),
            (LATIN, 5.0, 11.0),
            ("〈〉～", 7.5, 15.0),
            ("!", 6.0, 15.0),
            ("，", 12.0, 5.0),
        ]);
        let mut work_info = work_name.clone();
        work_info.insert('「', Adj { x: 10.0, y: 14.0, angle: Some(270.0) });
        work_info.insert('」', Adj { x: 6.0, y: 15.0, angle: Some(270.0) });
        let name = table(&[
            ("。、", 4.0, 2.0),
            (SMALL_KANA, 1.0, 1.0),
            ("ぉ", 1.0, 1.0),
            ("ー", 8.0, 5.0),
            ("(", 8.5, 7.0),
            (")", 8.5, 1.0),
            ("（", 5.5, 10.0),
            ("）", 5.0, 11.0),
        ]);
        let department_year = table(&[
            ("。、", 6.0, 4.0),
            ("0123456789", 1.5, 0.0),
            ("ー", 7.0, 17.0),
        ]);
        let rotated = ROTATED_BASE.chars().chain(LATIN.chars()).chain(FW_LATIN.chars()).collect();
        Tables { hanging, punctuation, work_info, name, department_year, rotated }
    })
}

// ==========================================
// 描画ヘルパー
// ==========================================

struct Painter<'a> {
    ops: Vec<Op>,
    t: &'a Tables,
}

impl Painter<'_> {
    fn glyph(&mut self, ch: char, x: f32, y: f32, size: f32, adj: Adj) {
        let angle = adj
            .angle
            .or_else(|| self.t.rotated.contains(&ch).then_some(270.0));
        self.ops.push(Op::Glyph { ch, x: x + adj.x, y: y + adj.y, size, angle });
    }

    /// 1 行の縦書き（折り返しなし）。
    fn vertical(&mut self, text: &str, x: f32, y: f32, size: f32, spacing: f32, adj: &Table) {
        for (i, ch) in text.chars().enumerate() {
            let a = adj.get(&ch).copied().unwrap_or_default();
            self.glyph(ch, x, y - i as f32 * size * spacing, size, a);
        }
    }

    /// 折り返し・ぶら下げ付きの縦書き。行は右から左へ進む。
    fn vertical_wrap(&mut self, text: &str, x: f32, y: f32, size: f32, spacing: f32, max_chars: usize, line_spacing: f32, adj: &Table) {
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
            let mut a = if hanging {
                self.t.hanging.get(&ch).or_else(|| adj.get(&ch)).copied().unwrap_or_default()
            } else {
                adj.get(&ch).copied().unwrap_or_default()
            };
            if hanging {
                a.y += size * spacing;
            }
            self.glyph(ch, cx, cy, size, a);
            if hanging {
                cx -= line_spacing;
                cy = y;
                count = 0;
            } else {
                cy -= size * spacing;
                count += 1;
            }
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
fn wrap_count(text: &str, max_chars: usize) -> usize {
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
fn pick_x(options: &[f32], text: &str, max_chars: usize) -> f32 {
    let n = wrap_count(text, max_chars);
    options[n.min(options.len() - 1)]
}

// ==========================================
// 名票 1 枚
// ==========================================

fn top(y: f32) -> f32 {
    y + DY_TOP
}
fn bottom(y: f32) -> f32 {
    y + DY_BOTTOM
}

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

    let t = p.t;

    // 学部学年
    p.vertical(&e.department_year, 250.0 + ox, top(780.0), 18.0, 1.0, &t.department_year);

    // 名前とふりがな
    let (x, mut y) = (250.0 + ox, top(495.0));
    for ch in e.name.chars() {
        let a = t.name.get(&ch).copied().unwrap_or_default();
        p.glyph(ch, x, y, 18.0, a);
        y -= 18.0;
    }
    if !e.name.is_empty() && !e.furigana.is_empty() {
        y -= 0.5;
    }
    for ch in e.furigana.chars() {
        let a = t.name.get(&ch).copied().unwrap_or_default();
        p.glyph(ch, x + 2.75, y, 13.0, a);
        y -= 13.0;
    }

    // 作品情報
    p.vertical(&e.work_info, 206.0 + ox, top(780.0), 18.0, 1.0, &t.work_info);

    // 釈文・コメント
    let x = pick_x(&[152.0, 162.0, 172.0], &e.shakubun, 55) + ox;
    p.vertical_wrap(&e.shakubun, x, top(786.0), 10.0, 1.0, 55, 20.0, &t.punctuation);
    let x = pick_x(&[70.0, 80.0, 85.0, 95.0, 105.0], &e.comment, 55) + ox;
    p.vertical_wrap(&e.comment, x, top(786.0), 10.0, 1.0, 55, 20.0, &t.punctuation);

    // 下段（臨書の解説欄）
    p.horizontal_wrap(&e.rinsho_kaisetsu, 25.0 + ox, bottom(170.0), 10.0, 25, false);
    p.horizontal_wrap(&e.work_info_exp, 150.0 + ox, bottom(190.0), 14.0, 25, true);
}

fn center_line(p: &mut Painter) {
    p.line(HALF_WIDTH, 0.0, HALF_WIDTH, PAGE_HEIGHT, 0.5, 0.5, Some((2.0, 4.0)));
}

/// 1 ページ分の描画命令。`right` が None なら左側だけ（個別出力）。
pub fn page(left: &Entry, right: Option<&Entry>, with_center_line: bool) -> Vec<Op> {
    let mut p = Painter { ops: Vec::new(), t: tables() };
    draw_card(&mut p, left, OFFSET_LEFT);
    if let Some(r) = right {
        draw_card(&mut p, r, OFFSET_RIGHT);
    }
    if with_center_line {
        center_line(&mut p);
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
}

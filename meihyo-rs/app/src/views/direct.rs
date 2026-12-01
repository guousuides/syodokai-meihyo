//! 名票に直接入力する画面。
//!
//! 名票の文字を押すとその位置にカーソルが出て、そのまま打ち込める（名票の上で編集する）。
//! 実際の文字は見えない入力欄で受け取り（日本語入力にも対応）、名票の描画で見せる。
//! 入力は CSV の 1 行として保存される。

use eframe::egui::{self, Color32, CornerRadius, FontId, Key, Margin, Modifiers, RichText, Stroke};
use egui::text::{CCursor, CCursorRange};
use meihyo_core::{Adjustments, work_column, CardKind, Entry, Field, Op, Region};

use crate::app::App;
use crate::render::View;
use crate::{render, theme};

#[derive(Default)]
pub struct State {
    /// 入力中の欄と、その中の項目番号
    active: Option<(Region, usize)>,
    /// 次のフレームで入力欄にカーソルを置く
    focus: bool,
    /// 次のフレームでカーソルを置く文字位置
    set_cursor: Option<usize>,
}

/// 欄の中の入力項目。
struct Item {
    column: String,
    label: &'static str,
    multiline: bool,
}

fn item(column: impl Into<String>, label: &'static str, multiline: bool) -> Item {
    Item { column: column.into(), label, multiline }
}

/// 欄ごとの入力項目（名票に書かれる順）。
fn items(region: Region, rinsho: bool, kind: CardKind) -> Vec<Item> {
    let col = |base: &str| work_column(base, rinsho);
    let group = kind == CardKind::Group;
    if kind == CardKind::Copybook {
        // 法帖コピー: 「学部学年　　姓　名」、「臨　「作品名」　作者」、釈文
        return match region {
            Region::Name => vec![item("学部", "学部", false), item("学年", "学年", false), item("姓", "姓", false), item("名", "名", false)],
            Region::WorkInfo => vec![item("作品名", "作品名", false), item("作者", "作者（いなければ「作者不明」）", false)],
            Region::Shakubun => vec![item("釈文", "釈文", true)],
            _ => Vec::new(),
        };
    }
    if kind == CardKind::Freshman {
        // 新入生: 個人情報の列に「学部学年　名前（ふりがな）」、作品名、コメント
        return match region {
            Region::Name => vec![
                item("学部", "学部", false),
                item("学年", "学年", false),
                item("名前", "名前", false),
                item("ふりがな", "ふりがな", false),
            ],
            Region::WorkInfo => vec![item("作品名", "作品名", false)],
            Region::Comment => vec![item("コメント", "コメント", true)],
            _ => Vec::new(),
        };
    }
    match region {
        Region::DepartmentYear if group => vec![item("団体名", "団体名", false)],
        Region::DepartmentYear => vec![item("学部", "学部", false), item("学年", "学年", false)],
        Region::Name => vec![item("氏名", "氏名", false), item("ふりがな", "ふりがな", false)],
        Region::WorkInfo if rinsho => vec![item("作者名", "作者名（いなければ「作者不明」）", false), item(col("作品名"), "作品名", false)],
        Region::WorkInfo => vec![item("創作の種類", "創作の種類（例：自由作品）", false), item(col("作品名"), "作品名", false)],
        Region::Shakubun => vec![item(col("釈文"), "釈文", true)],
        Region::Comment => vec![item(col("コメント"), "コメント", true)],
        Region::Bottom => Vec::new(),
    }
}

fn region_label(region: Region, kind: CardKind) -> &'static str {
    match (kind, region) {
        (CardKind::Group, Region::DepartmentYear) => "団体名",
        (CardKind::Freshman, Region::Name) => "個人情報",
        (CardKind::Freshman, Region::WorkInfo) => "作品名",
        (CardKind::Copybook, Region::Name) => "学部学年・名前",
        _ => region.label(),
    }
}

/// 名票の上で、各項目が何文字目から書かれているか（描かれた字の並びでの位置）。
fn offsets(region: Region, entry: &Entry, values: &[String]) -> Vec<usize> {
    let len = |s: &str| s.chars().count();
    if entry.is_copybook() {
        return match region {
            // 「学部学年　　姓　名」
            Region::Name => {
                let (dept, year, sei) = (len(&values[0]), len(&values[1]), len(&values[2]));
                let name_start = dept + year + 2;
                vec![0, dept, name_start, name_start + sei + usize::from(sei > 0)]
            }
            // 「臨　「作品名」　作者」
            Region::WorkInfo => vec![3, 3 + len(&values[0]) + 2],
            _ => vec![0; values.len()],
        };
    }
    if entry.is_freshman() && region == Region::Name {
        // 「学部学年　名前（ふりがな）」
        let (dept, year, name) = (len(&values[0]), len(&values[1]), len(&entry.name));
        let name_start = dept + year + 1;
        let paren = usize::from(!entry.furigana.is_empty());
        return vec![0, dept, name_start, name_start + name + paren];
    }
    match region {
        // 「学部 学年」と空白 1 つで並ぶ
        Region::DepartmentYear if values.len() == 2 => vec![0, len(&values[0]) + 1],
        // 氏名のあとに「（ふりがな）」、合作は（）なし
        Region::Name => {
            let paren = !entry.is_group() && !entry.furigana.is_empty();
            vec![0, len(&entry.name) + usize::from(paren)]
        }
        // 作品情報は「臨　作者名　「作品名」」のように並ぶ
        Region::WorkInfo if !entry.is_freshman() => {
            let info: Vec<char> = entry.work_info.chars().collect();
            let find = |s: &str| {
                let s: Vec<char> = s.chars().collect();
                (!s.is_empty()).then(|| info.windows(s.len()).position(|w| w == s.as_slice())).flatten()
            };
            let first = find(&values[0]).unwrap_or(0);
            let title = info.iter().position(|c| *c == '「').map(|i| i + 1).unwrap_or(info.len());
            vec![first, title]
        }
        _ => vec![0; values.len()],
    }
}

/// 文字位置 → 描かれた字の数（改行は字にならない）。
fn glyphs_before(value: &str, chars: usize) -> usize {
    value.chars().take(chars).filter(|c| *c != '\n').count()
}

/// 描かれた字の数 → 文字位置。
fn chars_for_glyphs(value: &str, glyphs: usize) -> usize {
    let mut seen = 0;
    for (i, c) in value.chars().enumerate() {
        if seen == glyphs {
            return i;
        }
        if c != '\n' {
            seen += 1;
        }
    }
    value.chars().count()
}

/// 欄の中の字（調整前のマスの左下と大きさ、pt）を、描かれた順に。
fn region_glyphs(ops: &[Op], region: Region, rect: [f32; 4]) -> Vec<(f32, f32, f32)> {
    let [x0, y0, x1, y1] = rect;
    ops.iter()
        .filter_map(|op| match op {
            Op::Glyph { cell, size, field, .. } => {
                let kind_ok = match region {
                    _ if *field == Field::Freshman => true,
                    Region::Name if *field == Field::CopybookName => true,
                    Region::WorkInfo if *field == Field::CopybookInfo => true,
                    Region::Shakubun if *field == Field::CopybookBody => true,
                    Region::DepartmentYear => *field == Field::DepartmentYear,
                    Region::Name => *field == Field::Name,
                    Region::WorkInfo => *field == Field::WorkInfo,
                    Region::Shakubun | Region::Comment => matches!(field, Field::Body | Field::Hanging),
                    _ if *field == Field::Hanging => true,
                    Region::Bottom => false,
                };
                let inside = cell.0 >= x0 - 2.0 && cell.0 <= x1 + 2.0 && cell.1 >= y0 - 20.0 && cell.1 <= y1 + 20.0;
                (kind_ok && inside).then_some((cell.0, cell.1, *size))
            }
            _ => None,
        })
        .collect()
}

/// カーソルを置く場所（字のマスの上端の線、pt）: (左, 上, 幅)
fn caret_at(glyphs: &[(f32, f32, f32)], g: usize, kind: CardKind, region: Region, adj: &Adjustments) -> (f32, f32, f32) {
    let (asc, _) = meihyo_core::em_box_ratio();
    if let Some(&(x, y, size)) = glyphs.get(g) {
        (x, y + asc * size, size)
    } else if let Some(&(x, y, size)) = glyphs.last() {
        // 最後の字の次のマス
        (x, y - size + asc * size, size)
    } else {
        let (x, y, size) = meihyo_core::region_start(kind, region, adj);
        (x, y + asc * size, size)
    }
}

pub fn show(app: &mut App, ui: &mut egui::Ui) {
    // CSV がなければ、白紙を 1 枚用意する
    if app.doc.is_none() || app.doc.as_ref().is_some_and(|d| d.entries.is_empty()) {
        add_blank(app);
    }
    let n = app.doc.as_ref().map(|d| d.entries.len()).unwrap_or(0);
    app.selected = app.selected.min(n.saturating_sub(1));

    toolbar(app, ui, n);
    ui.add_space(8.0);

    let Some(entry) = app.selected_entry().cloned() else { return };
    let kind = entry.kind;
    let ops = meihyo_core::page(&entry, None, false, &app.adj);
    let (w, h) = meihyo_core::card_size(kind);
    // 字が読める大きさで、名票の上の方から始める（名票の種類ごとに拡大率を覚える）
    let zoom_id = format!("direct_{kind:?}");
    const ZOOM: f32 = 2.2;
    let area = ui.available_size() - egui::vec2(0.0, 38.0); // 拡大ボタンの行を除いた表示範囲
    let fit = (area.x / w).min(area.y / h) * 0.96;
    let pan = (h * fit * ZOOM - area.y) / 2.0 + 8.0;
    render::initial_zoom(ui, &zoom_id, ZOOM, egui::vec2(0.0, pan));
    let out = render::zoom_preview(ui, &zoom_id, &ops, egui::vec2(w, h), false, false, false);
    let Some(view) = out.view else { return };
    let painter = ui.painter_at(out.clip);

    let regions: Vec<(Region, [f32; 4], egui::Rect)> = meihyo_core::regions(kind, &app.adj)
        .into_iter()
        .map(|(r, b)| (r, b, egui::Rect::from_two_pos(view.to_screen(b[0], b[3]), view.to_screen(b[2], b[1]))))
        .collect();

    // --- 欄の枠・案内 ---
    let hovered = out.hover_at.and_then(|p| regions.iter().find(|(_, _, r)| r.contains(p)).map(|(g, _, _)| *g));
    for (region, _, rect) in &regions {
        let active = app.direct.active.map(|(r, _)| r) == Some(*region);
        if active {
            painter.rect_filled(rect.shrink(1.0), 0.0, theme::ACCENT.gamma_multiply(0.08));
            painter.rect_stroke(rect.shrink(1.0), 0.0, Stroke::new(1.5, theme::ACCENT.gamma_multiply(0.8)), egui::StrokeKind::Inside);
        } else if hovered == Some(*region) {
            painter.rect_stroke(rect.shrink(1.0), 0.0, Stroke::new(1.5, theme::ACCENT.gamma_multiply(0.6)), egui::StrokeKind::Inside);
        }
        if !active && is_empty(&entry, *region) && *region != Region::Bottom {
            placeholder(&painter, *rect, region_label(*region, kind), view.scale);
        }
    }

    // --- 押した場所にカーソルを置く ---
    if let Some(p) = out.clicked_at {
        let hit = regions.iter().find(|(_, _, r)| r.contains(p));
        match hit {
            // 下段は作者名・作品名から自動で入るので、作品名の入力へ
            Some((Region::Bottom, _, _)) => start(app, Region::WorkInfo, 1, None),
            Some((region, _, _)) if region_is_empty_click(&entry, *region) => start(app, *region, 0, Some(0)),
            Some((region, bounds, _)) => {
                let (k, c) = pick_position(app, &entry, &ops, *region, *bounds, &view, p);
                start(app, *region, k, Some(c));
            }
            None => app.direct.active = None,
        }
    }

    if let Some((region, k)) = app.direct.active {
        let bounds = regions.iter().find(|(r, _, _)| *r == region).map(|(_, b, _)| *b).unwrap_or_default();
        edit_in_place(app, ui, &entry, &ops, region, k, bounds, &view, &zoom_id);
    }
}

/// 押した位置 → (項目番号, 文字位置)
fn pick_position(app: &App, entry: &Entry, ops: &[Op], region: Region, bounds: [f32; 4], view: &View, p: egui::Pos2) -> (usize, usize) {
    let Some(doc) = &app.doc else { return (0, 0) };
    let list = items(region, entry.is_rinsho(), entry.kind);
    let values: Vec<String> = list.iter().map(|it| cell(doc, app.selected, &it.column)).collect();
    let glyphs = region_glyphs(ops, region, bounds);
    if glyphs.is_empty() || list.is_empty() {
        return (0, 0);
    }
    // いちばん近い字。最後の字より下を押したら末尾
    let center = |&(x, y, size): &(f32, f32, f32)| view.to_screen(x + size / 2.0, y + size * 0.38);
    let mut g = glyphs
        .iter()
        .enumerate()
        .min_by(|a, b| center(a.1).distance(p).total_cmp(&center(b.1).distance(p)))
        .map(|(i, _)| i)
        .unwrap_or(0);
    let last = glyphs.last().unwrap();
    if region != Region::Shakubun && region != Region::Comment && p.y > center(last).y + last.2 * view.scale * 0.5 {
        g = glyphs.len();
    }
    let offs = offsets(region, entry, &values);
    let k = (0..list.len()).rev().find(|&k| offs[k] <= g).unwrap_or(0);
    let c = chars_for_glyphs(&values[k], g - offs[k]).min(values[k].chars().count());
    (k, c)
}

fn start(app: &mut App, region: Region, k: usize, cursor: Option<usize>) {
    app.direct.active = Some((region, k));
    app.direct.focus = true;
    app.direct.set_cursor = cursor;
}

fn cell(doc: &crate::app::Doc, row: usize, column: &str) -> String {
    doc.sheet.column(column).map(|c| doc.sheet.rows[row][c].clone()).unwrap_or_default()
}

/// 見えない入力欄で文字を受け取り、カーソルを名票の上に描く。
#[allow(clippy::too_many_arguments)]
fn edit_in_place(app: &mut App, ui: &mut egui::Ui, entry: &Entry, ops: &[Op], region: Region, k: usize, bounds: [f32; 4], view: &View, zoom_id: &str) {
    let row = app.selected;
    let kind = entry.kind;
    let list = items(region, entry.is_rinsho(), kind);
    if list.is_empty() {
        app.direct.active = None;
        return;
    }
    let k = k.min(list.len() - 1);
    let it = &list[k];
    let id = ui.make_persistent_id(("direct", it.column.as_str(), row));

    // --- キー操作（入力欄より先に受け取る）---
    let tab = ui.input_mut(|i| i.consume_key(Modifiers::NONE, Key::Tab));
    let back_tab = ui.input_mut(|i| i.consume_key(Modifiers::SHIFT, Key::Tab));
    let next_region = ui.input_mut(|i| i.consume_key(Modifiers::COMMAND, Key::Enter));
    if ui.input(|i| i.key_pressed(Key::Escape)) {
        app.direct.active = None;
        return;
    }
    if tab || next_region {
        move_next(app, kind, region, k, list.len(), next_region);
        return;
    }
    if back_tab {
        move_prev(app, kind, region, k);
        return;
    }

    // --- カーソル位置を決める ---
    if let Some(c) = app.direct.set_cursor.take() {
        let mut state = egui::TextEdit::load_state(ui.ctx(), id).unwrap_or_default();
        state.cursor.set_char_range(Some(CCursorRange::one(CCursor::new(c))));
        egui::TextEdit::store_state(ui.ctx(), id, state);
    }
    let Some(doc) = &mut app.doc else { return };
    let values: Vec<String> = list.iter().map(|it| cell(doc, row, &it.column)).collect();
    let char_pos = egui::TextEdit::load_state(ui.ctx(), id)
        .and_then(|s| s.cursor.char_range())
        .map(|r| r.primary.index.0)
        .unwrap_or_else(|| values[k].chars().count())
        .min(values[k].chars().count());
    let offs = offsets(region, entry, &values);
    let glyphs = region_glyphs(ops, region, bounds);
    let g = offs[k] + glyphs_before(&values[k], char_pos);
    let (cx, cy, size) = caret_at(&glyphs, g, kind, region, &app.adj);
    let a = view.to_screen(cx - 1.0, cy);
    let b = view.to_screen(cx + size + 1.0, cy);

    // カーソルが見えなくなったら、見える位置まで動かす
    render::keep_in_view(ui, zoom_id, a, ui.clip_rect());

    // カーソル（点滅する横線。縦書きなので字の上に引く）
    let time = ui.input(|i| i.time);
    if (time * 2.0) as i64 % 2 == 0 {
        ui.painter().line_segment([a, b], Stroke::new(2.5, theme::ACCENT));
    }
    ui.ctx().request_repaint_after(std::time::Duration::from_millis(500));

    // --- 見えない入力欄（日本語入力の候補窓がカーソルの近くに出るよう、そこに置く）---
    let c = doc.sheet.ensure_column(&it.column);
    let value = &mut doc.sheet.rows[row][c];
    let rect = egui::Rect::from_min_size(a, egui::vec2((b.x - a.x).max(8.0), size * view.scale));
    let response = ui
        .scope(|ui| {
            let v = ui.visuals_mut();
            v.selection.bg_fill = Color32::TRANSPARENT;
            v.selection.stroke = Stroke::NONE;
            v.text_cursor.stroke = Stroke::NONE;
            let edit = if it.multiline { egui::TextEdit::multiline(value) } else { egui::TextEdit::singleline(value) };
            ui.put(rect, edit.id(id).frame(egui::Frame::NONE).text_color(Color32::TRANSPARENT).desired_width(rect.width()))
        })
        .inner;
    if std::mem::take(&mut app.direct.focus) {
        response.request_focus();
    }
    let changed = response.changed();
    // 1 行の項目で Enter → 次の項目
    let enter = !it.multiline && response.lost_focus() && ui.input(|i| i.key_pressed(Key::Enter));
    if changed {
        doc.edited();
    }

    // --- いま入力している項目の名前（カーソルの右に小さく）---
    let rinsho = entry.is_rinsho();
    let mut toggle = None;
    egui::Area::new(egui::Id::unique("direct_chip"))
        .order(egui::Order::Foreground)
        .fixed_pos(egui::pos2(b.x + 10.0, a.y - 14.0))
        .show(ui.ctx(), |ui| {
            egui::Frame::new()
                .fill(theme::SURFACE)
                .stroke(Stroke::new(1.0, theme::ACCENT.gamma_multiply(0.7)))
                .corner_radius(CornerRadius::same(theme::RADIUS))
                .inner_margin(Margin::symmetric(10, 6))
                .show(ui, |ui| {
                    ui.horizontal(|ui| {
                        ui.label(RichText::new(it.label).strong().color(theme::ACCENT_TEXT));
                        if region == Region::WorkInfo && !matches!(kind, CardKind::Freshman | CardKind::Copybook) {
                            for (label, v) in [("臨書", true), ("創作", false)] {
                                if ui.selectable_label(rinsho == v, label).clicked() && rinsho != v {
                                    toggle = Some(if v { "臨" } else { "創作" });
                                }
                            }
                        }
                        let hint = if it.multiline { "Tab で次の欄" } else { "Enter・Tab で次へ" };
                        ui.label(RichText::new(format!("{hint}・Esc で終了")).size(12.0).color(theme::MUTED));
                    });
                });
        });
    if let Some(v) = toggle {
        let c = doc.sheet.ensure_column("作品形式");
        doc.sheet.rows[row][c] = v.to_string();
        doc.edited();
        app.direct.focus = true;
    }
    if enter {
        move_next(app, kind, region, k, list.len(), false);
    }
}

/// 次の項目（`whole_region` なら次の欄）へ。
fn move_next(app: &mut App, kind: CardKind, region: Region, k: usize, count: usize, whole_region: bool) {
    if !whole_region && k + 1 < count {
        start(app, region, k + 1, None);
        return;
    }
    let order = Region::order(kind);
    let i = order.iter().position(|r| *r == region).unwrap_or(0);
    start(app, order[(i + 1) % order.len()], 0, None);
}

fn move_prev(app: &mut App, kind: CardKind, region: Region, k: usize) {
    if k > 0 {
        start(app, region, k - 1, None);
        return;
    }
    let order = Region::order(kind);
    let i = order.iter().position(|r| *r == region).unwrap_or(0);
    let prev = order[(i + order.len() - 1) % order.len()];
    // 前の欄の最後の項目へ
    let last = items(prev, true, kind).len().saturating_sub(1);
    start(app, prev, last, None);
}

fn toolbar(app: &mut App, ui: &mut egui::Ui, n: usize) {
    ui.horizontal(|ui| {
        let i = app.selected;
        if ui.add_enabled(i > 0, egui::Button::new("◀  前へ")).clicked() {
            app.selected -= 1;
            app.direct.active = None;
        }
        ui.label(RichText::new(format!("{} / {n}", i + 1)).size(16.0).strong());
        if ui.add_enabled(i + 1 < n, egui::Button::new("次へ  ▶")).clicked() {
            app.selected += 1;
            app.direct.active = None;
        }
        ui.add_space(8.0);
        if ui.add(theme::primary("＋ 新しい名票")).clicked() {
            add_blank(app);
        }
        if let Some(doc) = &app.doc {
            let issues = doc.issues.get(i).map(|v| v.len()).unwrap_or(0);
            if issues > 0 {
                theme::tag(ui, &format!("要確認 {issues}"), theme::WARN, false);
            }
        }
        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
            if ui
                .add_enabled(n > 1, theme::ghost("この名票を削除"))
                .on_hover_text("ダブルクリックで削除します（元に戻せません）")
                .double_clicked()
            {
                if let Some(doc) = &mut app.doc {
                    doc.sheet.rows.remove(i);
                    doc.edited();
                }
                app.selected = i.saturating_sub(1);
                app.direct.active = None;
            }
        });
    });
    // 操作の案内は別の行に（ボタンと重ならないように）
    ui.label(RichText::new("名票の文字を押して入力・Enter／Tab で次へ・Esc で終了。作成モードは左のメニューで切り替えます").size(12.5).color(theme::MUTED));
}

/// 白紙の名票を 1 枚足して、最初の欄から入力を始める。
fn add_blank(app: &mut App) {
    if app.doc.is_none() {
        app.new_document(app.kind);
    }
    let Some(doc) = &mut app.doc else { return };
    let mut row = doc.sheet.empty_row();
    // 作品形式は臨書から始める（入力中に切り替えられる）
    if let Some(c) = doc.sheet.column("作品形式") {
        row[c] = "臨".into();
    }
    doc.sheet.rows.push(row);
    doc.edited();
    app.selected = doc.sheet.rows.len() - 1;
    let first = Region::order(doc.sheet.kind)[0];
    start(app, first, 0, Some(0));
}

/// 欄が空なら、押した場所に関係なく最初の項目の先頭から入力する。
fn region_is_empty_click(e: &Entry, region: Region) -> bool {
    is_empty(e, region)
}

fn is_empty(e: &Entry, region: Region) -> bool {
    if e.is_copybook() {
        return match region {
            Region::Name => e.department_year.trim().is_empty(),
            Region::WorkInfo => e.work_name.trim().is_empty(),
            Region::Shakubun => e.shakubun.trim().is_empty(),
            _ => true,
        };
    }
    if e.is_freshman() {
        return match region {
            Region::Name => e.department_year.trim().is_empty() && e.name.trim().is_empty() && e.furigana.trim().is_empty(),
            Region::WorkInfo => e.work_name.trim().is_empty(),
            Region::Comment => e.comment.trim().is_empty(),
            _ => true,
        };
    }
    match region {
        Region::DepartmentYear => e.department_year.trim().is_empty(),
        Region::Name => e.name.trim().is_empty(),
        Region::WorkInfo => e.work_name.trim().is_empty() && e.writer.trim().is_empty(),
        Region::Shakubun => e.shakubun.trim().is_empty(),
        Region::Comment => e.comment.trim().is_empty(),
        Region::Bottom => e.work_info_exp.trim().is_empty(),
    }
}

/// 空いている欄に、縦書きで薄く「ここに〇〇」と出す。
fn placeholder(painter: &egui::Painter, rect: egui::Rect, label: &str, scale: f32) {
    let size = (11.0 * scale).clamp(9.0, 22.0);
    let color = Color32::from_gray(185);
    let x = rect.center().x;
    let mut y = rect.top() + size * 1.4;
    for ch in format!("ここに{label}").chars() {
        if y > rect.bottom() - size {
            break;
        }
        painter.text(egui::pos2(x, y), egui::Align2::CENTER_CENTER, ch, FontId::proportional(size), color);
        y += size * 1.15;
    }
    painter.rect_stroke(rect.shrink(4.0), CornerRadius::same(2), Stroke::new(1.0, Color32::from_gray(225)), egui::StrokeKind::Inside);
}

//! 文字の位置調整画面。
//!
//! 縦書きは 1 文字ずつ置いているため、句読点・括弧・英字などは位置や回転を文字ごとに
//! 決める必要がある。ここでは文字をドラッグして、その量を目で見ながら決める。
//! 調整値は変更のたびに自動保存され、PDF にもそのまま使われる。

use std::collections::HashMap;

use eframe::egui::{self, Color32, CornerRadius, RichText, Sense, Stroke};
use meihyo_core::{Adj, Adjustments, Field, Op};

use crate::app::App;
use crate::render::{self, View};
use crate::theme;

pub struct State {
    pub field: Field,
    pub ch: Option<char>,
    samples: HashMap<Field, String>,
    new_char: String,
    /// true: 選択中の人の名票全体で調整する
    whole_card: bool,
    dragging: bool,
}

impl Default for State {
    fn default() -> Self {
        let samples = HashMap::from([
            (Field::DepartmentYear, "国際教養学部 4年".to_string()),
            (Field::Name, "長谷川ジョー／（はせがわ　じょー）".to_string()),
            (Field::WorkInfo, "臨　王羲之　「蘭亭序」".to_string()),
            (Field::Body, "初めて(行書)に「挑戦」しました。ＡＢＣ、ーー123→".to_string()),
            (Field::Hanging, "永和九年。歳在癸丑、暮春之初」".to_string()),
            (Field::CopybookName, "政治経済学部二年　　早稲田　太郎".to_string()),
            (Field::CopybookInfo, "臨　「蘭亭序」　王羲之".to_string()),
            (Field::CopybookBody, "永和九年、歳在癸丑。暮春之初（会于会稽山陰之蘭亭）".to_string()),
        ]);
        State { field: Field::WorkInfo, ch: Some('「'), samples, new_char: String::new(), whole_card: false, dragging: false }
    }
}

impl State {
    pub fn select(&mut self, field: Field, ch: char) {
        self.field = field;
        self.ch = Some(ch);
    }
}

pub fn show(app: &mut App, ui: &mut egui::Ui) {
    let avail = ui.available_size();
    ui.horizontal_top(|ui| {
        ui.vertical(|ui| {
            ui.set_width(250.0);
            ui.set_height(avail.y);
            sidebar(app, ui);
        });
        ui.add_space(4.0);
        let inspector_w = 280.0;
        ui.vertical(|ui| {
            ui.set_width(avail.x - 250.0 - inspector_w - 40.0);
            ui.set_height(avail.y);
            canvas(app, ui);
        });
        ui.add_space(4.0);
        ui.vertical(|ui| {
            ui.set_width(inspector_w);
            ui.set_height(avail.y);
            egui::ScrollArea::vertical().id_salt("inspector").auto_shrink(false).show(ui, |ui| inspector(app, ui));
        });
    });
}

// ==========================================
// 左: 欄と文字の選択
// ==========================================

fn sidebar(app: &mut App, ui: &mut egui::Ui) {
    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        ui.set_height(ui.available_height());
        theme::section_title(ui, "欄", "欄ごとに文字サイズが違うので、調整も欄ごとです");
        for field in Field::ALL {
            let count = app.adj.tables.get(&field).map(|t| t.len()).unwrap_or(0);
            let selected = app.adjust.field == field;
            let text = RichText::new(format!("{}　{count}", field.label()));
            if ui.add_sized([ui.available_width(), 30.0], egui::Button::selectable(selected, text)).clicked() && !selected {
                app.adjust.field = field;
                app.adjust.ch = None;
            }
        }

        ui.add_space(14.0);
        theme::section_title(ui, "調整している文字", "押すと選択。ドラッグでも選べます");
        let field = app.adjust.field;
        let chars: Vec<(char, Adj)> = app.adj.tables.get(&field).map(|t| t.iter().map(|(c, a)| (*c, *a)).collect()).unwrap_or_default();
        egui::ScrollArea::vertical().max_height(ui.available_height() - 80.0).auto_shrink(false).show(ui, |ui| {
            ui.horizontal_wrapped(|ui| {
                ui.spacing_mut().item_spacing = egui::vec2(4.0, 4.0);
                for (c, a) in chars {
                    let selected = app.adjust.ch == Some(c);
                    let button = egui::Button::selectable(selected, RichText::new(c.to_string()).size(18.0)).min_size(egui::vec2(34.0, 34.0));
                    let hover = format!("「{c}」 右 {:+.1} / 上 {:+.1}{}", a.x, a.y, a.angle.map(|d| format!(" / 回転 {d}°")).unwrap_or_default());
                    if ui.add(button).on_hover_text(hover).clicked() {
                        app.adjust.ch = Some(c);
                    }
                }
            });
        });

        ui.add_space(6.0);
        ui.horizontal(|ui| {
            ui.add(egui::TextEdit::singleline(&mut app.adjust.new_char).hint_text("文字").desired_width(60.0).char_limit(1));
            let c = app.adjust.new_char.chars().next();
            if ui.add_enabled(c.is_some(), egui::Button::new("この欄に追加")).clicked() {
                let c = c.unwrap();
                app.adj.table_mut(field).entry(c).or_default();
                app.adjust.ch = Some(c);
                app.adjust.new_char.clear();
                app.save_adjustments();
            }
        });
    });
}

// ==========================================
// 中央: ドラッグして調整するキャンバス
// ==========================================

fn canvas(app: &mut App, ui: &mut egui::Ui) {
    let field = app.adjust.field;
    let has_entry = app.selected_entry().is_some();

    ui.horizontal(|ui| {
        ui.selectable_value(&mut app.adjust.whole_card, false, "見本の文で調整");
        ui.add_enabled_ui(has_entry, |ui| {
            ui.selectable_value(&mut app.adjust.whole_card, true, "名票全体で確認")
                .on_disabled_hover_text("CSV を開くと、選択中の人の名票で確認できます");
        });
    });
    if !has_entry {
        app.adjust.whole_card = false;
    }
    if !app.adjust.whole_card {
        let sample = app.adjust.samples.entry(field).or_default();
        let hint = match field {
            Field::Name => "見本の文（「／」の後ろはふりがな）",
            Field::Hanging => "見本の文（4 文字で折り返し、句読点をぶら下げます）",
            _ => "見本の文（自由に書き換えられます）",
        };
        ui.add(egui::TextEdit::singleline(sample).hint_text(hint).desired_width(f32::INFINITY).margin(egui::vec2(10.0, 8.0)))
            .on_hover_text(hint);
    }
    ui.add_space(6.0);

    let (rect, response) = ui.allocate_exact_size(ui.available_size() - egui::vec2(0.0, 26.0), Sense::click_and_drag());
    let painter = ui.painter_at(rect);
    painter.rect_filled(rect, CornerRadius::same(10), Color32::WHITE);
    painter.rect_stroke(rect, CornerRadius::same(10), Stroke::new(1.0, theme::LINE), egui::StrokeKind::Inside);

    // 描く内容と表示範囲（pt）
    let (ops, bounds) = if app.adjust.whole_card {
        let entry = app.selected_entry().cloned().unwrap();
        let (w, h) = meihyo_core::card_size(entry.kind);
        (meihyo_core::page(&entry, None, false, &app.adj), egui::Rect::from_min_max(egui::pos2(0.0, 0.0), egui::pos2(w, h)))
    } else {
        let text = app.adjust.samples.get(&field).cloned().unwrap_or_default();
        let ops = meihyo_core::field_sample(field, &text, &app.adj);
        let b = sample_bounds(&ops);
        (ops, b)
    };
    let inner = rect.shrink(24.0);
    let scale = (inner.width() / bounds.width()).min(inner.height() / bounds.height()).min(if app.adjust.whole_card { 4.0 } else { 9.0 });
    // 中央寄せ
    let size = bounds.size() * scale;
    let origin = inner.center() - size / 2.0;
    let view = View { rect: egui::Rect::from_min_size(origin, size), left: bounds.min.x, top: bounds.max.y, scale };

    if app.adjust.whole_card {
        painter.rect_filled(view.rect, 0.0, Color32::WHITE);
        painter.rect_stroke(view.rect, 0.0, Stroke::new(1.0, theme::LINE), egui::StrokeKind::Outside);
    }

    let selected = app.adjust.ch;
    // マス目（見本のみ）と、調整前の位置のうす表示
    if !app.adjust.whole_card {
        let (asc, desc) = meihyo_core::em_box_ratio();
        for op in &ops {
            if let Op::Glyph { ch, size, cell, .. } = op {
                let r = egui::Rect::from_two_pos(view.to_screen(cell.0, cell.1 + asc * size), view.to_screen(cell.0 + size, cell.1 - desc * size));
                let is_sel = Some(*ch) == selected;
                painter.rect_stroke(r, 0.0, Stroke::new(1.0, if is_sel { theme::ACCENT.gamma_multiply(0.5) } else { Color32::from_gray(225) }), egui::StrokeKind::Inside);
                let guide = Stroke::new(0.5, Color32::from_gray(232));
                painter.extend(egui::Shape::dashed_line(&[r.center_top(), r.center_bottom()], guide, 3.0, 3.0));
                painter.extend(egui::Shape::dashed_line(&[r.left_center(), r.right_center()], guide, 3.0, 3.0));
            }
        }
        if let Some(c) = selected {
            let mut plain: Adjustments = app.adj.clone();
            for t in plain.tables.values_mut() {
                t.remove(&c);
            }
            let ghost_ops: Vec<Op> = meihyo_core::field_sample(field, &app.adjust.samples[&field], &plain)
                .into_iter()
                .filter(|op| matches!(op, Op::Glyph { ch, .. } if *ch == c))
                .collect();
            render::paint_ops(&painter, &view, &ghost_ops, &render::Style { ink: Color32::from_gray(205), highlight: None });
        }
    }

    let style = render::Style {
        ink: if app.adjust.whole_card { Color32::BLACK } else { Color32::from_gray(40) },
        highlight: selected.map(|c| (field, c, theme::ACCENT)),
    };
    let hits = render::paint_ops(&painter, &view, &ops, &style);

    // --- 操作 ---
    // 文字が重なっているときは、選択中の文字 → 指に近い文字 の順で選ぶ
    let hit_at = |pos: egui::Pos2| {
        let over: Vec<_> = hits.iter().filter(|h| h.drawn.expand(2.0).contains(pos)).collect();
        over.iter()
            .find(|h| Some(h.ch) == selected && h.field == field)
            .or_else(|| over.iter().min_by(|a, b| a.drawn.center().distance(pos).total_cmp(&b.drawn.center().distance(pos))))
            .copied()
            .or_else(|| hits.iter().find(|h| h.cell.contains(pos)))
    };
    if let Some(pos) = response.hover_pos() {
        if let Some(h) = hit_at(pos) {
            ui.ctx().set_cursor_icon(egui::CursorIcon::Grab);
            painter.rect_stroke(h.drawn.expand(1.0), 2.0, Stroke::new(1.0, theme::ACCENT.gamma_multiply(0.6)), egui::StrokeKind::Outside);
        }
    }
    if response.drag_started() || response.clicked() {
        if let Some(h) = response.interact_pointer_pos().and_then(hit_at) {
            app.adjust.field = h.field;
            app.adjust.ch = Some(h.ch);
            app.adjust.dragging = response.drag_started();
        }
    }
    let mut changed = false;
    if app.adjust.dragging && response.dragged() {
        if let Some(c) = app.adjust.ch {
            ui.ctx().set_cursor_icon(egui::CursorIcon::Grabbing);
            let d = response.drag_delta() / scale;
            let a = app.adj.table_mut(app.adjust.field).entry(c).or_default();
            a.x += d.x;
            a.y -= d.y;
        }
    }
    if response.drag_stopped() && app.adjust.dragging {
        app.adjust.dragging = false;
        if let Some(c) = app.adjust.ch {
            let a = app.adj.table_mut(app.adjust.field).entry(c).or_default();
            a.x = (a.x * 10.0).round() / 10.0;
            a.y = (a.y * 10.0).round() / 10.0;
        }
        changed = true;
    }
    // 矢印キーで微調整（0.5pt、Shift で 0.1pt）
    let typing = ui.ctx().memory(|m| m.focused().is_some());
    if let (Some(c), false) = (app.adjust.ch, typing) {
        let step = if ui.input(|i| i.modifiers.shift) { 0.1 } else { 0.5 };
        let (mut dx, mut dy) = (0.0, 0.0);
        ui.input(|i| {
            if i.key_pressed(egui::Key::ArrowLeft) { dx -= step; }
            if i.key_pressed(egui::Key::ArrowRight) { dx += step; }
            if i.key_pressed(egui::Key::ArrowUp) { dy += step; }
            if i.key_pressed(egui::Key::ArrowDown) { dy -= step; }
        });
        if dx != 0.0 || dy != 0.0 {
            let a = app.adj.table_mut(app.adjust.field).entry(c).or_default();
            a.x = ((a.x + dx) * 10.0).round() / 10.0;
            a.y = ((a.y + dy) * 10.0).round() / 10.0;
            changed = true;
        }
    }
    if changed {
        app.save_adjustments();
    }

    ui.label(
        RichText::new("文字をドラッグして動かします。矢印キーで 0.5pt（Shift+矢印で 0.1pt）ずつ動きます。うすい灰色は調整前の位置です。")
            .size(12.5)
            .color(theme::MUTED),
    );
}

/// 見本の文の表示範囲（pt）。マスの外側に 1 マス分の余白をとる。
fn sample_bounds(ops: &[Op]) -> egui::Rect {
    let (asc, desc) = meihyo_core::em_box_ratio();
    let mut r = egui::Rect::NOTHING;
    for op in ops {
        if let Op::Glyph { size, cell, x, y, .. } = op {
            r.extend_with(egui::pos2(cell.0, cell.1 - desc * size));
            r.extend_with(egui::pos2(cell.0 + size, cell.1 + asc * size));
            r.extend_with(egui::pos2(*x, *y));
        }
    }
    if !r.is_positive() {
        return egui::Rect::from_min_size(egui::pos2(0.0, -20.0), egui::vec2(20.0, 40.0));
    }
    r.expand(10.0)
}

// ==========================================
// 右: 数値での調整・保存
// ==========================================

fn inspector(app: &mut App, ui: &mut egui::Ui) {
    let field = app.adjust.field;
    let defaults = Adjustments::default();
    let mut changed = false;

    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        match app.adjust.ch {
            None => {
                theme::section_title(ui, "文字を選んでください", "左の一覧か、中央の文字を押すと選べます");
            }
            Some(c) => {
                ui.horizontal(|ui| {
                    ui.label(RichText::new(c.to_string()).size(44.0));
                    ui.vertical(|ui| {
                        ui.add_space(6.0);
                        ui.label(RichText::new(field.label()).strong());
                        ui.label(RichText::new(format!("U+{:04X}", c as u32)).size(12.0).color(theme::MUTED));
                    });
                });
                ui.add_space(6.0);

                let mut a = app.adj.get(field, c);
                let before = a;
                egui::Grid::new("adj").num_columns(2).spacing([12.0, 10.0]).show(ui, |ui| {
                    ui.label("右へ（pt）");
                    ui.add(egui::DragValue::new(&mut a.x).speed(0.1).range(-60.0..=60.0).fixed_decimals(1));
                    ui.end_row();
                    ui.label("上へ（pt）");
                    ui.add(egui::DragValue::new(&mut a.y).speed(0.1).range(-60.0..=60.0).fixed_decimals(1));
                    ui.end_row();
                    ui.label("回転");
                    let rotated_default = app.adj.rotated.contains(c);
                    let label = |v: Option<f32>| match v {
                        None => format!("共通設定（{}）", if rotated_default { "90° 回す" } else { "回さない" }),
                        Some(d) if d == 0.0 => "回さない".to_string(),
                        Some(d) if d == 270.0 => "右に 90°（縦書き用）".to_string(),
                        Some(d) if d == 90.0 => "左に 90°".to_string(),
                        Some(d) => format!("{d}°"),
                    };
                    egui::ComboBox::from_id_salt("angle").selected_text(label(a.angle)).width(170.0).show_ui(ui, |ui| {
                        for v in [None, Some(0.0), Some(270.0), Some(90.0), Some(180.0)] {
                            ui.selectable_value(&mut a.angle, v, label(v));
                        }
                    });
                    ui.end_row();
                });
                if a != before {
                    app.adj.table_mut(field).insert(c, a);
                    changed = true;
                }

                let default = defaults.tables.get(&field).and_then(|t| t.get(&c)).copied();
                ui.add_space(4.0);
                ui.label(
                    RichText::new(match default {
                        Some(d) => format!("既定値：右 {:+.1} / 上 {:+.1}", d.x, d.y),
                        None => "既定値：調整なし".to_string(),
                    })
                    .size(12.5)
                    .color(theme::MUTED),
                );
                ui.add_space(6.0);
                ui.horizontal(|ui| {
                    if ui.add_enabled(default.is_some_and(|d| d != a), egui::Button::new("既定値に戻す")).clicked() {
                        app.adj.table_mut(field).insert(c, default.unwrap());
                        changed = true;
                    }
                    if ui.button("調整をやめる").on_hover_text("この欄でのこの文字の調整を消します（位置 0・回転は共通設定）").clicked() {
                        app.adj.table_mut(field).remove(&c);
                        changed = true;
                    }
                });
            }
        }
    });

    ui.add_space(12.0);
    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        theme::section_title(ui, "回転する文字（全欄共通）", "縦書きで 90° 回して描く文字です");
        changed |= ui
            .add(egui::TextEdit::multiline(&mut app.adj.rotated).desired_rows(3).desired_width(f32::INFINITY).margin(egui::vec2(10.0, 8.0)))
            .changed();
    });

    ui.add_space(12.0);
    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        theme::section_title(ui, "保存", "変更は自動で保存され、PDF にも使われます");
        ui.horizontal_wrapped(|ui| {
            if ui.button("書き出す…").on_hover_text("他の PC に調整を持っていくとき").clicked() {
                if let Some(path) = rfd::FileDialog::new().set_file_name("文字調整.json").add_filter("JSON", &["json"]).save_file() {
                    match std::fs::write(&path, app.adj.to_json()) {
                        Ok(()) => app.ok(format!("文字調整を書き出しました：{}", path.display())),
                        Err(e) => app.error(format!("書き出せませんでした: {e}")),
                    }
                }
            }
            if ui.button("読み込む…").clicked() {
                if let Some(path) = rfd::FileDialog::new().add_filter("JSON", &["json"]).pick_file() {
                    match std::fs::read_to_string(&path).map_err(|e| e.to_string()).and_then(|s| Adjustments::from_json(&s)) {
                        Ok(adj) => {
                            app.adj = adj;
                            changed = true;
                            app.ok("文字調整を読み込みました。");
                        }
                        Err(e) => app.error(e),
                    }
                }
            }
        });
        ui.add_space(4.0);
        ui.horizontal_wrapped(|ui| {
            if ui.button(format!("「{}」を既定値に", field.label())).clicked() {
                let table = defaults.tables.get(&field).cloned().unwrap_or_default();
                app.adj.tables.insert(field, table);
                changed = true;
            }
            if ui.button(RichText::new("すべて既定値に").color(theme::ERR)).on_hover_text("元に戻せません。必要なら先に書き出してください").clicked() {
                // テンプレートはこの画面の対象外なので残す
                app.adj = Adjustments { template: app.adj.template, presets: std::mem::take(&mut app.adj.presets), ..Adjustments::default() };
                changed = true;
            }
        });
        if let Some(p) = app.adjustments_path() {
            ui.add_space(4.0);
            ui.label(RichText::new(format!("保存先：{}", p.display())).size(11.5).color(theme::MUTED));
        }
    });

    if changed {
        app.save_adjustments();
    }
}

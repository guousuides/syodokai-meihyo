//! 名票に直接入力する画面。
//!
//! 白紙（または入力途中）の名票を大きく表示し、欄を押すとその横に入力欄が出る。
//! 入力はすぐ名票に反映され、CSV の 1 行として保存される。

use eframe::egui::{self, Color32, CornerRadius, FontId, Key, Margin, RichText, Stroke};
use meihyo_core::{work_column, Region, HALF_WIDTH, PAGE_HEIGHT};

use crate::app::App;
use crate::{render, theme};

#[derive(Default)]
pub struct State {
    /// 入力中の欄
    active: Option<Region>,
    /// 次のフレームで入力欄にカーソルを置く
    focus: bool,
    /// 次のフレームでカーソルを置く項目（列名）
    focus_column: Option<String>,
}

/// 欄ごとの入力項目: (CSV の列名, 表示名, 複数行か)
fn fields(region: Region, rinsho: bool) -> Vec<(String, &'static str, bool)> {
    let col = |base: &str| work_column(base, rinsho);
    match region {
        Region::DepartmentYear => vec![("学部".into(), "学部", false), ("学年".into(), "学年", false)],
        Region::Name => vec![("氏名".into(), "氏名", false), ("ふりがな".into(), "ふりがな", false)],
        Region::WorkInfo => {
            if rinsho {
                vec![("作者名".into(), "作者名（いなければ「無し」）", false), (col("作品名"), "作品名", false)]
            } else {
                vec![("創作の種類".into(), "創作の種類（例：自由作品）", false), (col("作品名"), "作品名", false)]
            }
        }
        Region::Shakubun => vec![(col("釈文"), "釈文", true)],
        Region::Comment => vec![(col("コメント"), "コメント", true)],
        Region::Bottom => Vec::new(),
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
    let ops = meihyo_core::page(&entry, None, false, &app.adj);
    let out = render::zoom_preview(ui, "direct", &ops, egui::vec2(HALF_WIDTH, PAGE_HEIGHT), false, false, false);
    let Some(view) = out.view else { return };
    let painter = ui.painter_at(out.clip);

    // --- 欄の枠・案内 ---
    let regions: Vec<(Region, egui::Rect)> = meihyo_core::regions()
        .into_iter()
        .map(|(r, [x0, y0, x1, y1])| (r, egui::Rect::from_two_pos(view.to_screen(x0, y1), view.to_screen(x1, y0))))
        .collect();
    let hovered = out.hover_at.and_then(|p| regions.iter().find(|(_, r)| r.contains(p)).map(|(g, _)| *g));
    for (region, rect) in &regions {
        let active = app.direct.active == Some(*region);
        if active {
            painter.rect_filled(rect.shrink(1.0), 0.0, theme::ACCENT.gamma_multiply(0.10));
            painter.rect_stroke(rect.shrink(1.0), 0.0, Stroke::new(2.0, theme::ACCENT), egui::StrokeKind::Inside);
        } else if hovered == Some(*region) {
            painter.rect_stroke(rect.shrink(1.0), 0.0, Stroke::new(1.5, theme::ACCENT.gamma_multiply(0.7)), egui::StrokeKind::Inside);
        }
        if is_empty(&entry, *region) && *region != Region::Bottom {
            placeholder(&painter, *rect, region.label(), view.scale);
        }
    }

    // --- 押された欄を入力中にする ---
    if let Some(p) = out.clicked_at {
        let hit = regions.iter().find(|(_, r)| r.contains(p)).map(|(g, _)| *g);
        // 下段は作者名・作品名から自動で入るので、作品情報の入力へ
        app.direct.active = hit.map(|g| if g == Region::Bottom { Region::WorkInfo } else { g });
        app.direct.focus = app.direct.active.is_some();
    }

    // --- 入力欄（名票の右に浮かべる）---
    if let Some(region) = app.direct.active {
        let rect = regions.iter().find(|(g, _)| *g == region).map(|(_, r)| *r).unwrap_or(view.rect);
        let x = (view.rect.right() + 16.0).min(out.clip.right() - 380.0);
        let y = rect.top().clamp(out.clip.top() + 8.0, out.clip.bottom() - 320.0);
        editor(app, ui.ctx(), region, egui::pos2(x, y));
    }

    // Esc で閉じる、Ctrl+Enter で次の欄へ
    if ui.input(|i| i.key_pressed(Key::Escape)) {
        app.direct.active = None;
    }
    if ui.input(|i| i.modifiers.command && i.key_pressed(Key::Enter)) {
        next_region(app);
    }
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
            let can_delete = n > 1;
            if ui
                .add_enabled(can_delete, theme::ghost("この名票を削除"))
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
            ui.label(RichText::new("欄を押して入力・Ctrl+Enter で次の欄・Esc で閉じる").size(12.5).color(theme::MUTED));
        });
    });
}

/// 入力欄。`pos` は左上の位置。
fn editor(app: &mut App, ctx: &egui::Context, region: Region, pos: egui::Pos2) {
    let row = app.selected;
    let Some(doc) = &mut app.doc else { return };
    let rinsho = doc.entries[row].is_rinsho();
    let focus = std::mem::take(&mut app.direct.focus);
    let focus_column = app.direct.focus_column.take();
    let mut next_focus = None;
    let mut changed = false;
    let mut go_next = false;

    egui::Area::new(egui::Id::unique("direct_editor"))
        .order(egui::Order::Foreground)
        .fixed_pos(pos)
        .show(ctx, |ui| {
            theme::card().inner_margin(Margin::same(16)).show(ui, |ui| {
                ui.set_width(340.0);
                theme::section_title(ui, region.label(), "");

                if region == Region::WorkInfo {
                    ui.horizontal(|ui| {
                        ui.label("作品形式");
                        let c = doc.sheet.ensure_column("作品形式");
                        let value = &mut doc.sheet.rows[row][c];
                        for (label, v) in [("臨書", "臨"), ("創作", "創作")] {
                            if ui.selectable_label(value == v, label).clicked() && value != v {
                                *value = v.to_string();
                                changed = true;
                            }
                        }
                    });
                    ui.add_space(4.0);
                }

                let list = fields(region, rinsho);
                for (k, (column, label, multiline)) in list.iter().enumerate() {
                    ui.label(RichText::new(*label).size(13.0).color(theme::MUTED));
                    let c = doc.sheet.ensure_column(column);
                    let value = &mut doc.sheet.rows[row][c];
                    let edit = if *multiline {
                        egui::TextEdit::multiline(value).desired_rows(5)
                    } else {
                        egui::TextEdit::singleline(value)
                    };
                    let response = ui.add(edit.id_salt(("direct", column.as_str())).desired_width(f32::INFINITY).margin(egui::vec2(10.0, 8.0)));
                    if (focus && k == 0) || focus_column.as_deref() == Some(column.as_str()) {
                        response.request_focus();
                    }
                    changed |= response.changed();
                    // 1 行の欄で Enter を押したら、次の項目（最後なら次の欄）へ
                    if !*multiline && response.lost_focus() && ui.input(|i| i.key_pressed(Key::Enter)) {
                        if k + 1 < list.len() {
                            next_focus = Some(list[k + 1].0.clone());
                        } else {
                            go_next = true;
                        }
                    }
                    ui.add_space(4.0);
                }

                // この欄に関係するチェック結果
                let columns: Vec<&str> = list.iter().map(|(c, _, _)| c.as_str()).chain(["作品形式"]).collect();
                for issue in doc.issues[row].iter().filter(|i| columns.contains(&i.column.as_str())) {
                    let color = if issue.severity == meihyo_core::Severity::Error { theme::ERR } else { theme::WARN };
                    theme::notice(ui, color, issue.message.clone());
                }

                ui.add_space(6.0);
                ui.horizontal(|ui| {
                    if ui.add(theme::primary("次の欄へ")).on_hover_text("Ctrl+Enter").clicked() {
                        go_next = true;
                    }
                    if ui.add(theme::ghost("閉じる")).on_hover_text("Esc").clicked() {
                        app.direct.active = None;
                    }
                });
            });
        });

    if changed {
        doc.edited();
    }
    app.direct.focus_column = next_focus;
    if go_next {
        next_region(app);
    }
}

fn next_region(app: &mut App) {
    let Some(current) = app.direct.active else { return };
    let i = Region::ORDER.iter().position(|r| *r == current).unwrap_or(0);
    app.direct.active = Some(Region::ORDER[(i + 1) % Region::ORDER.len()]);
    app.direct.focus = true;
}

/// 白紙の名票を 1 枚足して、最初の欄から入力を始める。
fn add_blank(app: &mut App) {
    if app.doc.is_none() {
        app.new_document();
    }
    let Some(doc) = &mut app.doc else { return };
    let mut row = doc.sheet.empty_row();
    // 作品形式は臨書から始める（入力欄で切り替えられる）
    if let Some(c) = doc.sheet.column("作品形式") {
        row[c] = "臨".into();
    }
    doc.sheet.rows.push(row);
    doc.edited();
    app.selected = doc.sheet.rows.len() - 1;
    app.direct.active = Some(Region::DepartmentYear);
    app.direct.focus = true;
}

fn is_empty(e: &meihyo_core::Entry, region: Region) -> bool {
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

//! 表で編集する画面（表計算ソフトのように CSV をそのまま編集）。

use eframe::egui::{self, RichText};
use egui_extras::{Column, TableBuilder};

use crate::app::App;
use crate::theme;

#[derive(Default)]
pub struct State {
    /// 選択中のセル（行, 列）
    pub cell: Option<(usize, usize)>,
    focus_editor: bool,
}

pub fn show(app: &mut App, ui: &mut egui::Ui) {
    toolbar(app, ui);
    ui.add_space(8.0);

    // 下部: 選択中のセルの編集欄
    egui::Panel::bottom("cell_editor")
        .resizable(true)
        .default_size(150.0)
        .min_size(110.0)
        .frame(egui::Frame::new().fill(theme::PAPER).inner_margin(egui::Margin { left: 0, right: 0, top: 10, bottom: 0 }))
        .show(ui, |ui| cell_editor(app, ui));

    theme::card().inner_margin(egui::Margin::same(6)).show(ui, |ui| {
        ui.set_width(ui.available_width());
        ui.set_height(ui.available_height());
        grid(app, ui);
    });
}

fn toolbar(app: &mut App, ui: &mut egui::Ui) {
    let Some(doc) = &mut app.doc else { return };
    let mut changed = false;
    ui.horizontal(|ui| {
        ui.label(RichText::new(format!("{} 行 × {} 列", doc.sheet.rows.len(), doc.sheet.headers.len())).color(theme::MUTED));
        ui.add_space(12.0);
        if ui.button("＋ 行を追加").clicked() {
            doc.sheet.rows.push(doc.sheet.empty_row());
            app.selected = doc.sheet.rows.len() - 1;
            app.table.cell = Some((app.selected, doc.sheet.column("氏名").unwrap_or(0)));
            app.table.focus_editor = true;
            changed = true;
        }
        let row = app.table.cell.map(|c| c.0).filter(|&r| r < doc.sheet.rows.len());
        if ui.add_enabled(row.is_some(), egui::Button::new("行を複製")).clicked() {
            let r = row.unwrap();
            let copy = doc.sheet.rows[r].clone();
            doc.sheet.rows.insert(r + 1, copy);
            app.table.cell = app.table.cell.map(|(_, c)| (r + 1, c));
            changed = true;
        }
        if ui.add_enabled(row.is_some(), egui::Button::new("行を削除")).clicked() {
            let r = row.unwrap();
            doc.sheet.rows.remove(r);
            app.table.cell = None;
            app.selected = r.min(doc.sheet.rows.len().saturating_sub(1));
            changed = true;
        }
        let missing: Vec<&str> = meihyo_core::STANDARD_COLUMNS.iter().copied().filter(|c| doc.sheet.column(c).is_none()).collect();
        if !missing.is_empty() && ui.button(format!("不足している列を追加（{}）", missing.len())).on_hover_text(missing.join("、")).clicked() {
            for c in missing {
                doc.sheet.ensure_column(c);
            }
            changed = true;
        }
        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
            ui.label(RichText::new("セルを押すと下の欄で編集できます").size(12.5).color(theme::MUTED));
        });
    });
    if changed {
        doc.edited();
    }
}

fn grid(app: &mut App, ui: &mut egui::Ui) {
    let Some(doc) = &app.doc else { return };
    let selected = app.table.cell;
    let mut clicked = None;

    egui::ScrollArea::horizontal().auto_shrink(false).show(ui, |ui| {
        TableBuilder::new(ui)
            .striped(true)
            .resizable(true)
            .sense(egui::Sense::click())
            .cell_layout(egui::Layout::left_to_right(egui::Align::Center))
            .column(Column::exact(52.0))
            .columns(Column::initial(150.0).at_least(60.0).clip(true), doc.sheet.headers.len())
            .header(32.0, |mut header| {
                header.col(|ui| {
                    ui.label(RichText::new("行").strong().color(theme::MUTED));
                });
                for h in &doc.sheet.headers {
                    header.col(|ui| {
                        ui.label(RichText::new(h).strong());
                    });
                }
            })
            .body(|body| {
                body.rows(30.0, doc.sheet.rows.len(), |mut row| {
                    let r = row.index();
                    row.set_selected(selected.is_some_and(|(sr, _)| sr == r));
                    let errors = doc.errors(r);
                    let warn = !doc.issues[r].is_empty();
                    row.col(|ui| {
                        let (text, color) = if errors > 0 {
                            (format!("{} ●", r + 1), theme::ERR)
                        } else if warn {
                            (format!("{} ●", r + 1), theme::WARN)
                        } else {
                            ((r + 1).to_string(), theme::MUTED)
                        };
                        ui.label(RichText::new(text).color(color).size(13.0));
                    });
                    for (c, value) in doc.sheet.rows[r].iter().enumerate() {
                        let col_issue = doc.issues[r].iter().any(|i| i.column == doc.sheet.headers[c]);
                        let (_, response) = row.col(|ui| {
                            if selected == Some((r, c)) {
                                ui.painter().rect_stroke(
                                    ui.max_rect(),
                                    2.0,
                                    egui::Stroke::new(2.0, theme::ACCENT),
                                    egui::StrokeKind::Inside,
                                );
                            }
                            let shown = value.replace('\n', " ⏎ ");
                            let mut text = RichText::new(shown).size(14.0);
                            if col_issue {
                                text = text.color(theme::ERR).underline();
                            }
                            ui.add(egui::Label::new(text).truncate().selectable(false));
                        });
                        if response.clicked() {
                            clicked = Some((r, c, false));
                        }
                        if response.double_clicked() {
                            clicked = Some((r, c, true));
                        }
                    }
                });
            });
    });

    if let Some((r, c, focus)) = clicked {
        app.table.cell = Some((r, c));
        app.selected = r;
        app.table.focus_editor |= focus;
    }
}

fn cell_editor(app: &mut App, ui: &mut egui::Ui) {
    let Some(doc) = &mut app.doc else { return };
    let Some((r, c)) = app.table.cell.filter(|&(r, c)| r < doc.sheet.rows.len() && c < doc.sheet.headers.len()) else {
        theme::card().show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.set_height(ui.available_height());
            ui.label(RichText::new("セルを選ぶと、ここで内容を編集できます（改行もそのまま入力できます）。").color(theme::MUTED));
        });
        return;
    };
    let header = doc.sheet.headers[c].clone();
    let issues: Vec<String> = doc.issues[r].iter().filter(|i| i.column == header).map(|i| i.message.clone()).collect();

    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        ui.horizontal(|ui| {
            ui.label(RichText::new(format!("{} 行目", r + 1)).color(theme::MUTED));
            ui.label(RichText::new(&header).strong().size(16.0));
            if !doc.entries[r].name.is_empty() {
                ui.label(RichText::new(format!("（{}）", doc.entries[r].name)).color(theme::MUTED));
            }
            for msg in &issues {
                ui.label(RichText::new(format!("※ {msg}")).color(theme::ERR).size(13.0));
            }
        });
        let response = ui.add_sized(
            [ui.available_width(), ui.available_height().max(48.0)],
            egui::TextEdit::multiline(&mut doc.sheet.rows[r][c]).margin(egui::vec2(8.0, 6.0)),
        );
        if app.table.focus_editor {
            response.request_focus();
            app.table.focus_editor = false;
        }
        if response.changed() {
            doc.edited();
        }
    });
}

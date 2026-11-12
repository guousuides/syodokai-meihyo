//! レビュー画面: 1 人ずつ、入力内容・チェック結果・名票を並べて確認し、その場で直す。

use eframe::egui::{self, RichText};
use meihyo_core::{CardKind, work_column, Severity};

use crate::app::{App, Mode};
use crate::{render, theme};

#[derive(Default)]
pub struct State {
    /// 要確認の人だけを順に見る
    pub only_issues: bool,
}

/// 名票に使う基本の列（この順で表示）。
const BASIC: [&str; 8] = ["氏名", "ふりがな", "学部", "学年", "作品形式", "作者名", "創作の種類", "再提出"];
/// 合作は学部・学年の代わりに団体名。
const BASIC_GROUP: [&str; 7] = ["団体名", "氏名", "ふりがな", "作品形式", "作者名", "創作の種類", "再提出"];

/// 新入生は作品の列も含めて、フォームの列そのまま。
const BASIC_FRESHMAN: [&str; 7] = ["名前", "ふりがな", "学部", "学年", "再提出", "作品名", "コメント"];

/// 法帖コピーもフォームの列そのまま。
const BASIC_COPYBOOK: [&str; 8] = ["姓", "名", "学部", "学年", "作品名", "作者", "釈文", "写真"];

fn basic(kind: CardKind) -> &'static [&'static str] {
    match kind {
        CardKind::Personal => &BASIC,
        CardKind::Group => &BASIC_GROUP,
        CardKind::Freshman => &BASIC_FRESHMAN,
        CardKind::Copybook => &BASIC_COPYBOOK,
    }
}
const WORK: [&str; 3] = ["作品名", "釈文", "コメント"];

pub fn show(app: &mut App, ui: &mut egui::Ui) {
    let Some(doc) = &app.doc else { return };
    if doc.entries.is_empty() {
        ui.label("行がありません。「表で編集」で行を追加してください。");
        return;
    }
    app.selected = app.selected.min(doc.entries.len() - 1);

    // 見る順番（要確認だけに絞ることもできる）
    let order: Vec<usize> = (0..doc.entries.len())
        .filter(|&i| !app.review.only_issues || !doc.issues[i].is_empty() || i == app.selected)
        .collect();
    let pos = order.iter().position(|&i| i == app.selected).unwrap_or(0);

    // --- 上部の送りボタン ---
    let mut go = None;
    ui.horizontal(|ui| {
        if ui.add_enabled(pos > 0, egui::Button::new("◀  前へ")).clicked() {
            go = Some(order[pos - 1]);
        }
        ui.label(RichText::new(format!("{} / {}", pos + 1, order.len())).size(16.0).strong());
        if ui.add_enabled(pos + 1 < order.len(), egui::Button::new("次へ  ▶")).clicked() {
            go = Some(order[pos + 1]);
        }
        ui.add_space(12.0);
        ui.checkbox(&mut app.review.only_issues, "要確認の人だけ");
        let next_issue = (app.selected + 1..doc.entries.len())
            .chain(0..app.selected)
            .find(|&i| !doc.issues[i].is_empty());
        if let Some(next) = next_issue {
            if ui.button("次の要確認へ").clicked() {
                go = Some(next);
            }
        }
        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
            ui.label(RichText::new("← → キーでも移動できます（入力中以外）").size(12.0).color(theme::MUTED));
        });
    });
    let typing = ui.ctx().memory(|m| m.focused().is_some());
    if !typing {
        if ui.input(|i| i.key_pressed(egui::Key::ArrowRight)) && pos + 1 < order.len() {
            go = Some(order[pos + 1]);
        }
        if ui.input(|i| i.key_pressed(egui::Key::ArrowLeft)) && pos > 0 {
            go = Some(order[pos - 1]);
        }
    }
    if let Some(i) = go {
        app.selected = i;
    }
    ui.add_space(8.0);

    let avail = ui.available_size();
    let preview_w = super::preview_width(avail);
    ui.horizontal_top(|ui| {
        ui.vertical(|ui| {
            ui.set_width(avail.x - preview_w - 20.0);
            ui.set_height(avail.y);
            form(app, ui);
        });
        ui.add_space(4.0);
        ui.vertical(|ui| {
            ui.set_width(preview_w);
            let Some(entry) = app.selected_entry().cloned() else { return };
            ui.label(RichText::new("名票").size(16.0).strong());
            ui.label(RichText::new("入力するとすぐ反映されます。文字を押すと位置調整へ").size(12.0).color(theme::MUTED));
            ui.add_space(4.0);
            let out = render::card_preview(ui, "review", &entry, &app.adj);
            if let Some((field, ch)) = out.glyph {
                app.adjust.select(field, ch);
                app.mode = Mode::Adjust;
            }
            if out.fullscreen {
                app.enter_fullscreen(ui.ctx());
            }
        });
    });
}

fn form(app: &mut App, ui: &mut egui::Ui) {
    let row = app.selected;
    let Some(doc) = &mut app.doc else { return };
    let rinsho = doc.entries[row].is_rinsho();
    let kind = doc.sheet.kind;
    // 新入生・法帖コピーは作品の列も基本情報に含めている
    let freshman = matches!(kind, CardKind::Freshman | CardKind::Copybook);
    let issues = doc.issues[row].clone();

    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        ui.set_height(ui.available_height());
        egui::ScrollArea::vertical().auto_shrink(false).show(ui, |ui| {
            let title = if doc.entries[row].name.is_empty() { "（名前なし）".to_string() } else { doc.entries[row].name.clone() };
            ui.horizontal(|ui| {
                ui.label(RichText::new(title).size(22.0).strong());
                ui.label(RichText::new(format!("{} 行目", row + 1)).color(theme::MUTED));
            });
            ui.add_space(6.0);
            super::issue_list(ui, &issues);
            ui.add_space(10.0);

            let mut changed = false;
            let flagged = |col: &str| {
                issues.iter().filter(|i| i.column == col).map(|i| i.severity).min()
            };

            ui.label(RichText::new("基本情報").size(15.0).strong().color(theme::MUTED));
            egui::Grid::new("basic").num_columns(2).spacing([16.0, 10.0]).min_col_width(96.0).show(ui, |ui| {
                for &col in basic(kind) {
                    let Some(c) = doc.sheet.column(col) else { continue };
                    field_label(ui, col, flagged(col));
                    if col == "作品形式" {
                        ui.horizontal(|ui| {
                            let value = &mut doc.sheet.rows[row][c];
                            for (label, v) in [("臨書", "臨"), ("創作", "創作")] {
                                if ui.selectable_label(value == v, label).clicked() && value != v {
                                    *value = v.to_string();
                                    changed = true;
                                }
                            }
                            changed |= ui.add(egui::TextEdit::singleline(value).id_salt(("field", c)).desired_width(120.0)).changed();
                        });
                    } else {
                        changed |= text_field(ui, c, &mut doc.sheet.rows[row][c], col == "コメント");
                    }
                    ui.end_row();
                }
            });

            // 新入生は作品の列も基本情報に入っている
            if !freshman {
            ui.add_space(12.0);
            ui.label(RichText::new(if rinsho { "作品（臨書）" } else { "作品（創作）" }).size(15.0).strong().color(theme::MUTED));
            egui::Grid::new("work").num_columns(2).spacing([16.0, 10.0]).min_col_width(96.0).show(ui, |ui| {
                for base in WORK {
                    let col = work_column(base, rinsho);
                    let Some(c) = doc.sheet.column(&col) else { continue };
                    field_label(ui, base, flagged(&col));
                    changed |= text_field(ui, c, &mut doc.sheet.rows[row][c], base != "作品名");
                    ui.end_row();
                }
            });
            }

            // 名票に使わない列（反対側の作品形式の列・タイムスタンプなど）
            let work: Vec<String> = if freshman { Vec::new() } else { WORK.iter().map(|b| work_column(b, rinsho)).collect() };
            let shown: Vec<String> = basic(kind).iter().map(|s| s.to_string()).chain(work).collect();
            let others: Vec<usize> = (0..doc.sheet.headers.len()).filter(|&c| !shown.contains(&doc.sheet.headers[c])).collect();
            if !others.is_empty() {
                ui.add_space(12.0);
                egui::CollapsingHeader::new(RichText::new("その他の列（名票には使われません）").color(theme::MUTED))
                    .id_salt("others")
                    .show(ui, |ui| {
                        egui::Grid::new("others").num_columns(2).spacing([16.0, 10.0]).min_col_width(96.0).show(ui, |ui| {
                            for c in others {
                                ui.label(RichText::new(&doc.sheet.headers[c]).color(theme::MUTED));
                                let multiline = doc.sheet.rows[row][c].contains('\n');
                                changed |= text_field(ui, c, &mut doc.sheet.rows[row][c], multiline);
                                ui.end_row();
                            }
                        });
                    });
            }

            let missing: Vec<&str> = basic(kind).iter().copied().filter(|c| doc.sheet.column(c).is_none()).collect();
            if !missing.is_empty() {
                ui.add_space(10.0);
                ui.horizontal_wrapped(|ui| {
                    ui.label(RichText::new(format!("CSV にない列：{}", missing.join("・"))).size(13.0).color(theme::MUTED));
                    if ui.small_button("列を追加").clicked() {
                        for c in &missing {
                            doc.sheet.ensure_column(c);
                        }
                        changed = true;
                    }
                });
            }

            if changed {
                doc.edited();
            }
        });
    });
}

fn field_label(ui: &mut egui::Ui, text: &str, severity: Option<Severity>) {
    let color = match severity {
        Some(Severity::Error) => theme::ERR,
        Some(Severity::Warning) => theme::WARN,
        None => theme::INK,
    };
    let mark = if severity.is_some() { "● " } else { "" };
    ui.label(RichText::new(format!("{mark}{text}")).color(color));
}

/// 入力欄。ID を列番号で固定して、チェック結果の増減で配置が動いても入力中の欄が変わらないようにする。
fn text_field(ui: &mut egui::Ui, column: usize, value: &mut String, multiline: bool) -> bool {
    let width = ui.available_width().max(200.0);
    let edit = if multiline {
        egui::TextEdit::multiline(value).desired_rows(3)
    } else {
        egui::TextEdit::singleline(value)
    }
    .id_salt(("field", column));
    ui.add(edit.desired_width(width).margin(egui::vec2(10.0, 8.0))).changed()
}

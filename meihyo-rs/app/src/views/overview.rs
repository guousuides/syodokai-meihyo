//! 一覧・PDF 出力画面。

use eframe::egui::{self, CornerRadius, FontId, RichText, Sense, Stroke};

use crate::app::{App, Mode};
use crate::{render, theme};

pub fn show(app: &mut App, ui: &mut egui::Ui) {
    let avail = ui.available_size();
    let preview_w = super::preview_width(avail);

    ui.horizontal_top(|ui| {
        ui.vertical(|ui| {
            ui.set_width(avail.x - preview_w - 20.0);
            ui.set_height(avail.y);
            export_card(app, ui);
            ui.add_space(12.0);
            list_card(app, ui);
        });
        ui.add_space(4.0);
        ui.vertical(|ui| {
            ui.set_width(preview_w);
            preview(app, ui);
        });
    });
}

fn list_card(app: &mut App, ui: &mut egui::Ui) {
    let Some(doc) = &app.doc else { return };
    let rinsho = doc.entries.iter().filter(|e| e.is_rinsho()).count();
    let flagged = doc.people_with_issues();

    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        ui.set_height(ui.available_height());
        ui.horizontal(|ui| {
            ui.label(RichText::new("出品者一覧").size(18.0).strong());
            ui.add_space(8.0);
            ui.label(
                RichText::new(format!("{} 名　臨書 {rinsho}・創作 {}", doc.entries.len(), doc.entries.len() - rinsho))
                    .color(theme::MUTED),
            );
            if flagged > 0 {
                ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                    if ui.link(format!("要確認 {flagged} 名をレビューする →")).clicked() {
                        app.review.only_issues = true;
                        app.mode = Mode::Review;
                        if let Some(first) = doc.issues.iter().position(|i| !i.is_empty()) {
                            app.selected = first;
                        }
                    }
                });
            }
        });
        ui.label(RichText::new("名前を押すと右に名票が表示されます。ダブルクリックでレビュー画面を開きます。").size(13.0).color(theme::MUTED));
        ui.add_space(6.0);

        let mut clicked = None;
        let mut open_review = false;
        egui::ScrollArea::vertical().auto_shrink(false).show(ui, |ui| {
            for (i, entry) in doc.entries.iter().enumerate() {
                let (rect, response) = ui.allocate_exact_size(egui::vec2(ui.available_width(), 46.0), Sense::click());
                let painter = ui.painter();
                let selected = i == app.selected;
                if selected {
                    painter.rect_filled(rect, CornerRadius::same(6), theme::ACCENT_SOFT);
                    painter.rect_stroke(rect, CornerRadius::same(6), Stroke::new(1.0, theme::ACCENT), egui::StrokeKind::Inside);
                } else if response.hovered() {
                    painter.rect_filled(rect, CornerRadius::same(6), theme::HOVER);
                } else {
                    painter.hline(rect.x_range().shrink(4.0), rect.bottom(), Stroke::new(1.0, theme::LINE));
                }
                let y = rect.center().y;
                painter.text(egui::pos2(rect.left() + 30.0, y), egui::Align2::RIGHT_CENTER, (i + 1).to_string(), FontId::proportional(12.5), theme::MUTED);
                let name = if entry.name.is_empty() { "（名前なし）" } else { &entry.name };
                painter.text(egui::pos2(rect.left() + 44.0, y), egui::Align2::LEFT_CENTER, name, FontId::proportional(16.0), theme::INK);

                // 作品情報はタグに重ならない幅で切る
                let work_left = rect.left() + 170.0;
                let work_right = rect.right() - 230.0;
                if work_right > work_left + 40.0 {
                    let galley = painter.layout(entry.work_info.clone(), FontId::proportional(13.5), theme::MUTED, f32::INFINITY);
                    let clip = egui::Rect::from_x_y_ranges(work_left..=work_right, rect.y_range());
                    painter
                        .with_clip_rect(clip)
                        .galley(egui::pos2(work_left, y - galley.size().y / 2.0), galley, theme::MUTED);
                }
                super::paint_entry_tags(painter, egui::pos2(rect.right() - 10.0, y), entry, &doc.issues[i]);

                if response.clicked() {
                    clicked = Some(i);
                }
                if response.double_clicked() {
                    open_review = true;
                }
            }
        });
        if let Some(i) = clicked {
            app.selected = i;
        }
        if open_review {
            app.mode = Mode::Review;
        }
    });
}

fn export_card(app: &mut App, ui: &mut egui::Ui) {
    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        theme::section_title(ui, "PDF を作る", "");
        let width = (ui.available_width() - 10.0) / 2.0;
        ui.horizontal(|ui| {
            if ui.add(theme::big_button("まとめて 1 つの PDF", "A4 1 枚に 2 人ずつ（印刷用）").min_size(egui::vec2(width, 64.0))).clicked() {
                export_combined(app);
            }
            if ui.add(theme::big_button("1 人ずつ別の PDF", "選んだフォルダに nameplate フォルダを作って保存").min_size(egui::vec2(width, 64.0))).clicked() {
                export_individual(app);
            }
        });
        let flagged = app.doc.as_ref().map(|d| d.people_with_issues()).unwrap_or(0);
        if flagged > 0 {
            ui.add_space(4.0);
            ui.label(RichText::new(format!("※ 要確認が {flagged} 名います。そのまま出力もできます。")).size(13.0).color(theme::WARN));
        }
    });
}

fn preview(app: &mut App, ui: &mut egui::Ui) {
    let Some(entry) = app.selected_entry().cloned() else { return };
    ui.horizontal(|ui| {
        ui.label(RichText::new(format!("プレビュー：{}", entry.name)).size(16.0).strong());
    });
    ui.label(RichText::new("文字を押すと、その文字の位置を調整できます").size(12.0).color(theme::MUTED));
    ui.add_space(4.0);
    let out = render::card_preview(ui, "overview", &entry, &app.adj);
    if let Some((field, ch)) = out.glyph {
        app.adjust.select(field, ch);
        app.mode = Mode::Adjust;
    }
    if out.fullscreen {
        app.enter_fullscreen(ui.ctx());
    }
}

pub fn export_combined(app: &mut App) {
    let Some(doc) = &app.doc else { return };
    let Some(path) = rfd::FileDialog::new()
        .set_title("PDF の保存先")
        .set_file_name("名票.pdf")
        .add_filter("PDF", &["pdf"])
        .save_file()
    else {
        return;
    };
    let result = meihyo_core::combined_pdf(&doc.entries, &app.adj)
        .and_then(|pdf| std::fs::write(&path, pdf).map_err(|e| format!("保存できませんでした: {e}")));
    match result {
        Ok(()) => app.ok(format!("PDF を保存しました：{}", path.display())),
        Err(e) => app.error(e),
    }
}

pub fn export_individual(app: &mut App) {
    let Some(doc) = &app.doc else { return };
    let Some(dir) = rfd::FileDialog::new()
        .set_title("PDF を保存するフォルダ（中に nameplate フォルダを作ります）")
        .pick_folder()
    else {
        return;
    };
    let dir = dir.join("nameplate");
    let n = doc.entries.len();
    let result = std::fs::create_dir_all(&dir)
        .map_err(|e| format!("フォルダを作れませんでした: {e}"))
        .and_then(|_| {
            doc.entries.iter().try_for_each(|e| {
                let pdf = meihyo_core::individual_pdf(e, &app.adj)?;
                std::fs::write(dir.join(e.file_name()), pdf).map_err(|err| format!("{} の保存に失敗しました: {err}", e.name))
            })
        });
    match result {
        Ok(()) => app.ok(format!("{n} 件の PDF を保存しました：{}", dir.display())),
        Err(e) => app.error(e),
    }
}

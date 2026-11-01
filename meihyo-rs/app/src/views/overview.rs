//! 一覧・PDF 出力画面。

use eframe::egui::{self, CornerRadius, FontId, RichText, Sense, Stroke};

use crate::app::{App, Mode};
use crate::{render, theme};

/// 一覧の並び（画面だけ。PDF の順番は CSV のまま）。
#[derive(Clone, Copy, PartialEq, Eq, Default)]
pub enum Sort {
    #[default]
    Input,
    Furigana,
    Department,
    Issues,
}

impl Sort {
    const ALL: [Sort; 4] = [Sort::Input, Sort::Furigana, Sort::Department, Sort::Issues];

    fn label(self) -> &'static str {
        match self {
            Sort::Input => "入力順",
            Sort::Furigana => "ふりがな順",
            Sort::Department => "学部順",
            Sort::Issues => "要確認を先に",
        }
    }
}

#[derive(Default)]
pub struct State {
    pub query: String,
    pub sort: Sort,
}

/// 検索と並べ替えのあとの、一覧に出す行番号。
fn visible_rows(doc: &crate::app::Doc, state: &State) -> Vec<usize> {
    let query = state.query.trim();
    let mut rows: Vec<usize> = (0..doc.entries.len())
        .filter(|&i| {
            let e = &doc.entries[i];
            query.is_empty() || [&e.name, &e.furigana, &e.department_year, &e.work_info].iter().any(|s| s.contains(query))
        })
        .collect();
    match state.sort {
        Sort::Input => {}
        Sort::Furigana => rows.sort_by_key(|&i| doc.entries[i].furigana.clone()),
        Sort::Department => rows.sort_by_key(|&i| doc.entries[i].department_year.clone()),
        Sort::Issues => rows.sort_by_key(|&i| doc.issues[i].is_empty()),
    }
    rows
}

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
        ui.horizontal(|ui| {
            ui.add(egui::TextEdit::singleline(&mut app.overview.query).hint_text("名前・学部・作品で検索").desired_width(240.0));
            egui::ComboBox::from_id_salt("overview_sort").selected_text(app.overview.sort.label()).show_ui(ui, |ui| {
                for sort in Sort::ALL {
                    ui.selectable_value(&mut app.overview.sort, sort, sort.label());
                }
            });
            ui.label(RichText::new("画面の並びだけで、PDF の順番は変わりません").size(12.0).color(theme::MUTED));
        });
        ui.add_space(6.0);
        let rows = visible_rows(doc, &app.overview);

        let mut clicked = None;
        let mut open_review = false;
        egui::ScrollArea::vertical().auto_shrink(false).show(ui, |ui| {
            for &i in &rows {
                let entry = &doc.entries[i];
                let (rect, response) = ui.allocate_exact_size(egui::vec2(ui.available_width(), 46.0), Sense::click());
                let painter = ui.painter();
                let selected = i == app.selected;
                if selected {
                    painter.rect_filled(rect, CornerRadius::same(6), theme::SELECTED);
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
        let width = (ui.available_width() - 20.0) / 3.0;
        let per_page = meihyo_core::per_page(app.kind);
        ui.horizontal(|ui| {
            let combined_note = format!("A4 1 枚に {per_page} 人ずつ");
            if ui.add(theme::big_button("まとめて 1 つの PDF", &combined_note).min_size(egui::vec2(width, 64.0))).clicked() {
                export_combined(app);
            }
            if ui.add(theme::big_button("1 人ずつ別の PDF", "nameplate フォルダに保存").min_size(egui::vec2(width, 64.0))).clicked() {
                export_individual(app);
            }
            if ui.add(theme::big_button("印刷する", "PDF アプリで開いて印刷").min_size(egui::vec2(width, 64.0))).clicked() {
                print(app);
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

/// まとめた PDF を一時フォルダに作り、PC の既定の PDF アプリで開く（そこから印刷する）。
fn print(app: &mut App) {
    let Some(doc) = &app.doc else { return };
    let path = std::env::temp_dir().join("meihyo_print.pdf");
    let result = meihyo_core::combined_pdf(&doc.entries, &app.adj)
        .and_then(|pdf| std::fs::write(&path, pdf).map_err(|e| format!("印刷用の PDF を作れませんでした: {e}")))
        .and_then(|_| open_with_default_app(&path).map_err(|e| format!("PDF を開けませんでした: {e}")));
    match result {
        Ok(()) => app.info("PDF を開きました。開いたアプリから印刷してください（用紙 A4・倍率 100%）。"),
        Err(e) => app.error(e),
    }
}

fn open_with_default_app(path: &std::path::Path) -> std::io::Result<()> {
    #[cfg(target_os = "windows")]
    let mut command = {
        let mut c = std::process::Command::new("cmd");
        c.args(["/C", "start", ""]).arg(path);
        c
    };
    #[cfg(target_os = "macos")]
    let mut command = {
        let mut c = std::process::Command::new("open");
        c.arg(path);
        c
    };
    #[cfg(not(any(target_os = "windows", target_os = "macos")))]
    let mut command = {
        let mut c = std::process::Command::new("xdg-open");
        c.arg(path);
        c
    };
    command.spawn().map(|_| ())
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

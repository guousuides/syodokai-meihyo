//! フォント画面: 表示できない文字の確認と、対応フォントの追加・おすすめ。

use std::collections::BTreeMap;
use std::sync::{Arc, Mutex};

use eframe::egui::{self, RichText};

use crate::app::App;
use crate::{fonts, theme};

#[derive(Default)]
pub struct State {
    pub search: Arc<Mutex<fonts::Search>>,
}

/// おすすめの無料フォント（名前, 説明, 入手先）。
const RECOMMENDED: [(&str, &str, &str); 2] = [
    (
        "IPAmj明朝",
        "人名の異体字（髙・﨑・𠮷 など）に最も多く対応（約 6 万字）。名票の IPAex明朝 と字形が近く、無料で使えます。まず試すならこれです。",
        "https://moji.or.jp/mojikiban/font/",
    ),
    (
        "BIZ UD明朝",
        "Windows 10 以降に入っていることが多い明朝体です。「この PC から探す」で見つかれば、そのまま使えます。",
        "https://fonts.google.com/specimen/BIZ+UDMincho",
    ),
];

/// CSV 内で、どのフォントにもない文字 → 使っている人の名前。
fn missing_chars(app: &App) -> BTreeMap<char, Vec<String>> {
    let mut map: BTreeMap<char, Vec<String>> = BTreeMap::new();
    let Some(doc) = &app.doc else { return map };
    for e in &doc.entries {
        let texts = [&e.name, &e.furigana, &e.department_year, &e.work_info, &e.work_info_exp, &e.shakubun, &e.comment];
        for c in texts.iter().flat_map(|t| t.chars()) {
            if !c.is_whitespace() && !c.is_control() && !meihyo_core::has_glyph(c) {
                let names = map.entry(c).or_default();
                if !names.contains(&e.name) {
                    names.push(e.name.clone());
                }
            }
        }
    }
    map
}

pub fn show(app: &mut App, ui: &mut egui::Ui) {
    let missing = missing_chars(app);
    let avail = ui.available_size();
    ui.horizontal_top(|ui| {
        ui.vertical(|ui| {
            ui.set_width((avail.x - 20.0) * 0.42);
            ui.set_height(avail.y);
            egui::ScrollArea::vertical().id_salt("fonts_left").auto_shrink(false).show(ui, |ui| {
                in_use(app, ui);
                ui.add_space(12.0);
                recommended(ui);
            });
        });
        ui.add_space(4.0);
        ui.vertical(|ui| {
            ui.set_width((avail.x - 20.0) * 0.58);
            ui.set_height(avail.y);
            egui::ScrollArea::vertical().id_salt("fonts_right").auto_shrink(false).show(ui, |ui| {
                missing_card(app, ui, &missing);
            });
        });
    });
}

fn in_use(app: &mut App, ui: &mut egui::Ui) {
    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        theme::section_title(ui, "使うフォント", "上から順に探し、最初に見つかったフォントで描きます（PDF・画面とも同じ）");
        egui::Grid::new("fonts").num_columns(3).spacing([10.0, 8.0]).show(ui, |ui| {
            ui.label(RichText::new("1").color(theme::MUTED));
            ui.label(RichText::new(meihyo_core::BASE_FONT_NAME).strong());
            ui.label(RichText::new("同梱・基本").size(12.5).color(theme::MUTED));
            ui.end_row();
            let mut action = None;
            for (i, (name, _)) in app.fonts.list.iter().enumerate() {
                ui.label(RichText::new((i + 2).to_string()).color(theme::MUTED));
                ui.label(name);
                ui.horizontal(|ui| {
                    if i > 0 && ui.small_button("上へ").clicked() {
                        action = Some((i, true));
                    }
                    if ui.small_button("外す").clicked() {
                        action = Some((i, false));
                    }
                });
                ui.end_row();
            }
            if let Some((i, up)) = action {
                let r = if up { app.fonts.move_up(i) } else { app.fonts.remove(i) };
                app.fonts_changed(ui.ctx(), r);
            }
        });
        ui.add_space(8.0);
        if ui.button("フォントファイルを追加…").clicked() {
            if let Some(path) = rfd::FileDialog::new().add_filter("フォント", &["ttf", "otf", "ttc"]).pick_file() {
                let r = app.fonts.add(&path);
                app.font_added(ui.ctx(), r);
            }
        }
        ui.label(RichText::new("追加したフォントはアプリの設定フォルダにコピーして使います。").size(12.5).color(theme::MUTED));
    });
}

fn recommended(ui: &mut egui::Ui) {
    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        theme::section_title(ui, "おすすめの無料フォント", "PC に見つからないときは、ここから入手して「フォントファイルを追加」してください");
        for (name, note, url) in RECOMMENDED {
            ui.add_space(4.0);
            ui.label(RichText::new(name).strong().size(16.0));
            ui.label(RichText::new(note).size(13.5));
            ui.hyperlink_to(RichText::new(format!("入手先：{url}")).size(13.0), url);
            ui.add_space(6.0);
        }
        ui.label(RichText::new("※ 使えるのは TrueType 形式（.ttf・.ttc）です。CFF 形式の .otf は PDF に埋め込めません。").size(12.5).color(theme::MUTED));
    });
}

fn missing_card(app: &mut App, ui: &mut egui::Ui, missing: &BTreeMap<char, Vec<String>>) {
    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        if app.doc.is_none() {
            theme::section_title(ui, "表示できない文字", "CSV を開くと、フォントにない文字をここで確認できます");
            return;
        }
        if missing.is_empty() {
            theme::section_title(ui, "表示できない文字", "");
            theme::notice(ui, theme::OK, theme::OK_SOFT, "CSV の文字はすべて表示できます");
            return;
        }
        theme::section_title(ui, &format!("表示できない文字　{} 字", missing.len()), "このままだと PDF で空白になります");
        egui::Grid::new("missing").num_columns(2).striped(true).spacing([16.0, 8.0]).show(ui, |ui| {
            for (c, names) in missing {
                ui.label(RichText::new(format!("U+{:04X}", *c as u32)).monospace());
                ui.label(format!("{}　の入力", names.join("・")));
                ui.end_row();
            }
        });
        ui.add_space(10.0);

        let chars: Vec<char> = missing.keys().copied().collect();
        let search = app.fonts_view.search.clone();
        let running = search.lock().unwrap().running;
        if ui.add_enabled(!running, theme::primary("この PC から対応フォントを探す")).clicked() {
            fonts::start_search(search.clone(), chars.clone(), ui.ctx().clone());
        }

        let s = search.lock().unwrap();
        if s.running {
            ui.horizontal(|ui| {
                ui.spinner();
                ui.label(format!("調べています… {} / {}", s.done, s.total));
            });
        }
        if !s.running && s.total > 0 {
            ui.add_space(6.0);
            if s.results.is_empty() {
                theme::notice(ui, theme::WARN, theme::WARN_SOFT, "この PC には対応フォントがありませんでした。左の「おすすめの無料フォント」を入手してください。");
            } else {
                ui.label(RichText::new("見つかったフォント（上ほどおすすめ）").strong());
            }
        }
        let mut add = None;
        for (i, f) in s.results.iter().enumerate() {
            theme::card().inner_margin(egui::Margin::symmetric(12, 8)).show(ui, |ui| {
                ui.set_width(ui.available_width());
                ui.horizontal(|ui| {
                    if i == 0 && f.unsupported.is_none() {
                        theme::tag(ui, "おすすめ", theme::ACCENT, true);
                    }
                    ui.label(RichText::new(&f.name).strong());
                    ui.label(RichText::new(format!("{} / {} 字に対応", f.covers.len(), s.chars.len())).color(theme::MUTED));
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        let button = ui.add_enabled(f.unsupported.is_none(), egui::Button::new("このフォントを使う"));
                        if let Some(reason) = &f.unsupported {
                            button.on_disabled_hover_text(reason);
                        } else if button.clicked() {
                            add = Some(f.path.clone());
                        }
                    });
                });
                ui.label(RichText::new(f.path.display().to_string()).size(11.5).color(theme::MUTED));
            });
        }
        drop(s);
        if let Some(path) = add {
            let r = app.fonts.add(&path);
            app.font_added(ui.ctx(), r);
        }
    });
}

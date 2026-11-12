//! テンプレートの編集（枠の大きさ・線の太さと色の薄さ・切り取り線の位置と点線の間隔）。

use std::collections::BTreeMap;

use eframe::egui::{self, RichText};
use meihyo_core::{CardKind, Entry, LineStyle, Template};

use crate::app::App;
use crate::{render, theme};

const PT_PER_MM: f32 = 72.0 / 25.4;

/// 長さの入力（値は pt で持ち、mm で見せる）。
fn mm(ui: &mut egui::Ui, label: &str, value: &mut f32, range: std::ops::RangeInclusive<f32>) -> bool {
    let mut v = *value / PT_PER_MM;
    let changed = ui.add(egui::Slider::new(&mut v, range).step_by(0.5).suffix(" mm").text(label)).changed();
    if changed {
        *value = v * PT_PER_MM;
    }
    changed
}

/// 線の太さ・色の薄さ。`dash` なら点線の長さと間隔も。
fn line_style(ui: &mut egui::Ui, style: &mut LineStyle, dash: bool) -> bool {
    let mut changed = ui.add(egui::Slider::new(&mut style.width, 0.1..=3.0).step_by(0.1).suffix(" pt").text("太さ")).changed();
    let mut pale = style.gray * 100.0;
    if ui.add(egui::Slider::new(&mut pale, 0.0..=90.0).step_by(5.0).suffix(" %").text("色の薄さ（0 が黒）")).changed() {
        style.gray = pale / 100.0;
        changed = true;
    }
    if dash {
        // PDF の点線は整数の pt で指定する
        changed |= ui.add(egui::Slider::new(&mut style.dash.0, 1.0..=20.0).step_by(1.0).suffix(" pt").text("点の長さ")).changed();
        changed |= ui.add(egui::Slider::new(&mut style.dash.1, 1.0..=20.0).step_by(1.0).suffix(" pt").text("点の間隔")).changed();
    }
    changed
}

fn group(ui: &mut egui::Ui, title: &str, add: impl FnOnce(&mut egui::Ui) -> bool) -> bool {
    let mut changed = false;
    theme::card().show(ui, |ui| {
        ui.set_width(ui.available_width());
        ui.label(RichText::new(title).size(15.0).strong());
        ui.add_space(6.0);
        changed = add(ui);
    });
    ui.add_space(10.0);
    changed
}

/// 名前を付けて残す・呼び出す・消す。
fn presets(ui: &mut egui::Ui, list: &mut BTreeMap<String, Template>, t: &mut Template) -> bool {
    let mut changed = false;
    let id = ui.make_persistent_id("preset_name");
    let mut name: String = ui.data(|d| d.get_temp(id)).unwrap_or_default();
    ui.horizontal(|ui| {
        ui.add(egui::TextEdit::singleline(&mut name).hint_text("名前（例：2026 春展）").desired_width(220.0));
        let name_ok = !name.trim().is_empty();
        if ui.add_enabled(name_ok, egui::Button::new("今の設定を保存")).clicked() {
            list.insert(name.trim().to_string(), *t);
            name.clear();
            changed = true;
        }
    });
    ui.data_mut(|d| d.insert_temp(id, name));
    let mut remove = None;
    for (key, preset) in list.iter() {
        ui.horizontal(|ui| {
            ui.label(key);
            ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                if ui.add(theme::ghost("削除")).clicked() {
                    remove = Some(key.clone());
                }
                if ui.button("使う").clicked() {
                    *t = *preset;
                    changed = true;
                }
            });
        });
    }
    if let Some(key) = remove {
        list.remove(&key);
        changed = true;
    }
    changed
}

/// プレビュー用の見本（2 人目は創作にして、横の切り取り線も見えるようにする）。
fn samples(kind: CardKind) -> Vec<Entry> {
    let person = |name: &str, furigana: &str, work_type: &str, work_info: &str| Entry {
        name: name.into(),
        furigana: furigana.into(),
        department_year: "文学部　三年".into(),
        work_type: work_type.into(),
        work_info: work_info.into(),
        work_name: "蘭亭序".into(),
        shakubun: "永和九年、歳在癸丑。暮春之初、会于会稽山陰之蘭亭。".into(),
        comment: "線の太さを意識して書きました。".into(),
        kind,
        ..Default::default()
    };
    vec![
        person("佐藤大輔", "（さとうだいすけ）", "臨", "臨　王羲之　「蘭亭序」"),
        person("鈴木陽菜", "（すずきはるな）", "創作", "自由作品　「無心」"),
        person("高橋陽菜", "（たかはしはるな）", "創作", "自由作品　「無心」"),
    ]
}

pub fn show(app: &mut App, ui: &mut egui::Ui) {
    let kind = app.kind;
    let freshman = kind == CardKind::Freshman;
    if kind == CardKind::Copybook {
        theme::section_title(ui, "テンプレート", "法帖コピーには枠や切り取り線がないので、変更できる項目はありません。文字の位置は「文字の位置調整」で変えられます。");
        return;
    }
    let mut changed = false;
    let mut t = app.adj.template;

    // スライダーの線が背景に溶けないように
    ui.visuals_mut().widgets.inactive.bg_fill = theme::LINE;
    ui.spacing_mut().slider_width = 150.0;
    egui::Panel::left("template_controls")
        .exact_size(440.0)
        .frame(egui::Frame::new().inner_margin(egui::Margin { left: 0, right: 16, top: 0, bottom: 0 }))
        .show(ui, |ui| {
            egui::ScrollArea::vertical().show(ui, |ui| {
                theme::section_title(ui, "テンプレート", "変更はすぐ保存され、プレビューと PDF に反映されます。左のメニューの作成モードごとに見本が変わります。");
                changed |= group(ui, "保存したテンプレート", |ui| presets(ui, &mut app.adj.presets, &mut t));
                changed |= group(ui, "枠の大きさ", |ui| {
                    if freshman {
                        mm(ui, "幅", &mut t.freshman_width, 60.0..=95.0) | mm(ui, "高さ", &mut t.freshman_height, 100.0..=200.0)
                    } else {
                        let width = mm(ui, "幅", &mut t.card_width, 70.0..=100.0);
                        // 上下の枠がページからはみ出さない範囲に
                        let total = 280.0;
                        let top_max = (total - t.bottom_height / PT_PER_MM).min(250.0);
                        let top = mm(ui, "上段の高さ", &mut t.top_height, 120.0..=top_max);
                        let bottom_max = (total - t.top_height / PT_PER_MM).clamp(30.0, 100.0);
                        width | top | mm(ui, "下段の高さ", &mut t.bottom_height, 30.0..=bottom_max)
                    }
                });
                changed |= group(ui, "枠線", |ui| line_style(ui, &mut t.frame, false));
                changed |= group(ui, "縦の切り取り線（人と人の間）", |ui| {
                    mm(ui, "位置（右へ）", &mut t.cut_offset, -30.0..=30.0) | line_style(ui, &mut t.cut, true)
                });
                if !freshman {
                    changed |= group(ui, "横の切り取り線（創作の名票）", |ui| {
                        mm(ui, "位置（上へ）", &mut t.work_cut_offset, -20.0..=20.0) | line_style(ui, &mut t.work_cut, true)
                    });
                }
                if ui.button("既定に戻す").clicked() {
                    t = Template::default();
                    changed = true;
                }
            });
        });

    if changed {
        app.adj.template = t;
        app.save_adjustments();
    }

    let people = samples(kind);
    let count = meihyo_core::per_page(kind);
    let (ops, w, h) = meihyo_core::print_page(&people[..count], &app.adj);
    render::zoom_preview(ui, "template_preview", &ops, egui::vec2(w, h), false, false, false);
}

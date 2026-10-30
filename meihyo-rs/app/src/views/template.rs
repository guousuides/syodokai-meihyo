//! テンプレートの編集（枠の大きさ・線の太さと色の薄さ・切り取り線の位置と点線の間隔）。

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
    let mut changed = false;
    let mut t = app.adj.template;

    egui::Panel::left("template_controls")
        .exact_size(440.0)
        .frame(egui::Frame::new().inner_margin(egui::Margin { left: 0, right: 16, top: 0, bottom: 0 }))
        .show(ui, |ui| {
            egui::ScrollArea::vertical().show(ui, |ui| {
                theme::section_title(ui, "テンプレート", "変更はすぐ保存され、プレビューと PDF に反映されます。左のメニューの作成モードごとに見本が変わります。");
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

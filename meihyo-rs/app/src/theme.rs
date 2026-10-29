//! 見た目（色・フォント・余白）。

use std::sync::Arc;

use eframe::egui::{
    self, Color32, CornerRadius, FontData, FontDefinitions, FontFamily, FontId, FontTweak, Margin, RichText, Stroke, TextStyle,
};

pub const INK: Color32 = Color32::from_rgb(0x22, 0x20, 0x1d);
pub const MUTED: Color32 = Color32::from_rgb(0x7a, 0x74, 0x6b);
pub const LINE: Color32 = Color32::from_rgb(0xe2, 0xdd, 0xd3);
pub const PAPER: Color32 = Color32::from_rgb(0xf6, 0xf3, 0xed);
pub const SURFACE: Color32 = Color32::WHITE;
pub const HOVER: Color32 = Color32::from_rgb(0xf0, 0xec, 0xe4);
/// 朱色
pub const ACCENT: Color32 = Color32::from_rgb(0xa8, 0x32, 0x28);
pub const ACCENT_SOFT: Color32 = Color32::from_rgb(0xf6, 0xe4, 0xe0);
pub const OK: Color32 = Color32::from_rgb(0x2e, 0x6b, 0x45);
pub const OK_SOFT: Color32 = Color32::from_rgb(0xe5, 0xf1, 0xe8);
pub const WARN: Color32 = Color32::from_rgb(0x9a, 0x62, 0x0a);
pub const WARN_SOFT: Color32 = Color32::from_rgb(0xfb, 0xf0, 0xd9);
pub const ERR: Color32 = Color32::from_rgb(0xb4, 0x23, 0x18);
pub const ERR_SOFT: Color32 = Color32::from_rgb(0xfb, 0xe7, 0xe5);
pub const RINSHO: Color32 = Color32::from_rgb(0x28, 0x55, 0x8c);
pub const SOUSAKU: Color32 = Color32::from_rgb(0x6c, 0x3f, 0x8c);

/// 画面の文字もすべて同梱フォント（IPAex明朝）→ 追加フォントの順で描く（PDF と同じ順）。
/// OS のフォントは使わない。どれにもない記号（▶ など）だけ egui 同梱のフォントで補う。
pub fn set_fonts(ctx: &egui::Context, extra: &[meihyo_core::FontFile]) {
    let no_hinting = || FontTweak {
        // ヒンティング（線を画素に合わせる処理）を使うと、明朝体の細い横線が消えるので切る
        hinting: Some(false),
        ..Default::default()
    };
    let mut fonts = FontDefinitions::default();
    let mut names = vec!["ipaex".to_string()];
    fonts
        .font_data
        .insert("ipaex".into(), Arc::new(FontData::from_static(meihyo_core::FONT_BYTES).tweak(no_hinting())));
    for (i, f) in extra.iter().enumerate() {
        let name = format!("extra{i}");
        fonts.font_data.insert(name.clone(), Arc::new(FontData::from_owned(f.bytes.as_ref().clone()).tweak(no_hinting())));
        names.push(name);
    }
    for family in [FontFamily::Proportional, FontFamily::Monospace] {
        let list = fonts.families.entry(family).or_default();
        for (i, n) in names.iter().enumerate() {
            list.insert(i, n.clone());
        }
    }
    ctx.set_fonts(fonts);
}

pub fn install(ctx: &egui::Context) {
    set_fonts(ctx, &[]);

    ctx.all_styles_mut(|style| {
        style.text_styles = [
            (TextStyle::Heading, FontId::proportional(22.0)),
            (TextStyle::Body, FontId::proportional(15.0)),
            (TextStyle::Button, FontId::proportional(15.0)),
            (TextStyle::Small, FontId::proportional(12.0)),
            (TextStyle::Monospace, FontId::monospace(14.0)),
        ]
        .into();

        let s = &mut style.spacing;
        s.item_spacing = egui::vec2(10.0, 8.0);
        s.button_padding = egui::vec2(14.0, 6.0);
        s.interact_size.y = 30.0;
        s.window_margin = Margin::same(16);

        let v = &mut style.visuals;
        *v = egui::Visuals::light();
        v.panel_fill = PAPER;
        v.window_fill = SURFACE;
        v.extreme_bg_color = SURFACE;
        v.faint_bg_color = Color32::from_rgb(0xfa, 0xf8, 0xf4);
        v.override_text_color = Some(INK);
        v.hyperlink_color = ACCENT;
        v.selection.bg_fill = ACCENT_SOFT;
        v.selection.stroke = Stroke::new(1.5, INK);
        v.window_stroke = Stroke::new(1.0, LINE);
        v.window_corner_radius = CornerRadius::same(10);
        v.window_shadow.color = Color32::from_black_alpha(30);
        v.popup_shadow.color = Color32::from_black_alpha(25);

        let w = &mut v.widgets;
        let radius = CornerRadius::same(6);
        w.noninteractive.bg_stroke = Stroke::new(1.0, LINE);
        w.noninteractive.fg_stroke = Stroke::new(1.0, INK);
        w.noninteractive.corner_radius = radius;
        for (state, fill, stroke) in [
            (&mut w.inactive, SURFACE, Stroke::new(1.0, Color32::from_rgb(0xd3, 0xcd, 0xc2))),
            (&mut w.hovered, HOVER, Stroke::new(1.0, Color32::from_rgb(0x9c, 0x95, 0x8a))),
            (&mut w.active, Color32::from_rgb(0xe8, 0xe2, 0xd7), Stroke::new(1.0, INK)),
            (&mut w.open, HOVER, Stroke::new(1.0, INK)),
        ] {
            state.bg_fill = fill;
            state.weak_bg_fill = fill;
            state.bg_stroke = stroke;
            state.fg_stroke = Stroke::new(1.5, INK);
            state.corner_radius = radius;
            state.expansion = 0.0;
        }
    });
}

/// 白いカード状の枠。
pub fn card() -> egui::Frame {
    egui::Frame::new()
        .fill(SURFACE)
        .stroke(Stroke::new(1.0, LINE))
        .corner_radius(CornerRadius::same(10))
        .inner_margin(Margin::same(16))
}

/// 塗りつぶしの主ボタン。
pub fn primary(text: &str) -> egui::Button<'static> {
    egui::Button::new(RichText::new(text).color(Color32::WHITE).strong())
        .fill(INK)
        .stroke(Stroke::NONE)
        .min_size(egui::vec2(0.0, 36.0))
}

/// 2 行（見出し＋説明）の大きめのボタン。
pub fn big_button(title: &str, detail: &str) -> egui::Button<'static> {
    let mut job = egui::text::LayoutJob::default();
    job.append(title, 0.0, egui::TextFormat::simple(FontId::proportional(16.0), INK));
    job.append("\n", 0.0, egui::TextFormat::simple(FontId::proportional(8.0), INK));
    job.append(detail, 0.0, egui::TextFormat::simple(FontId::proportional(12.5), MUTED));
    egui::Button::new(job).min_size(egui::vec2(0.0, 64.0))
}

/// 小さな丸いラベル（臨書・創作・再提出など）。
pub fn tag(ui: &mut egui::Ui, text: &str, color: Color32, filled: bool) {
    let (fill, fg) = if filled { (color, Color32::WHITE) } else { (Color32::TRANSPARENT, color) };
    egui::Frame::new()
        .fill(fill)
        .stroke(Stroke::new(1.0, color))
        .corner_radius(CornerRadius::same(9))
        .inner_margin(Margin::symmetric(7, 1))
        .show(ui, |ui| ui.label(RichText::new(text).size(12.0).color(fg)));
}

/// 見出し＋補足。
pub fn section_title(ui: &mut egui::Ui, title: &str, note: &str) {
    ui.label(RichText::new(title).size(18.0).strong());
    if !note.is_empty() {
        ui.label(RichText::new(note).size(13.0).color(MUTED));
    }
    ui.add_space(4.0);
}

/// 色付きのお知らせ帯。
pub fn notice(ui: &mut egui::Ui, fg: Color32, bg: Color32, text: impl Into<String>) {
    egui::Frame::new()
        .fill(bg)
        .corner_radius(CornerRadius::same(6))
        .inner_margin(Margin::symmetric(12, 8))
        .show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.label(RichText::new(text.into()).color(fg));
        });
}

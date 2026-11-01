//! 見た目（色・フォント・部品）。
//!
//! 部品の作りは SAP Fundamental Styles（Fiori Horizon）に合わせている。
//! - シェルバー（上部）・サイドナビ・カード（見出し＋区切り線）・リスト・メッセージストリップ・ステータスラベル
//! - ボタンは 3 種類: 強調（青の塗り）／標準（枠＋青文字）／透明（文字だけ）
//! - 大きさは 2.25rem（36px）の操作部品・2.75rem（44px）のリスト行、角丸は部品 8px・カード 12px
//!
//! 色は濃い灰色の背景に青のアクセント。画面の文字はゴシック体、
//! 名票（プレビュー）は PDF と同じ IPAex明朝 で描く。

use std::sync::{Arc, Mutex};

use eframe::egui::{
    self, Color32, CornerRadius, FontData, FontDefinitions, FontFamily, FontId, FontTweak, Margin, RichText, Shadow, Stroke,
    TextStyle,
};

static GOTHIC_BYTES: &[u8] = include_bytes!("../../fonts/ipaexg.ttf");

const fn rgb(r: u8, g: u8, b: u8) -> Color32 {
    Color32::from_rgb(r, g, b)
}

// --- 色 ---

/// 本文
pub const INK: Color32 = rgb(0xe3, 0xe3, 0xe3);
/// 補足・ラベル
pub const MUTED: Color32 = rgb(0x96, 0x96, 0x96);
/// 区切り線
pub const LINE: Color32 = rgb(0x3a, 0x3a, 0x3a);
/// シェルバー・フッター
pub const SHELL: Color32 = rgb(0x16, 0x16, 0x16);
/// 画面の背景
pub const PAGE: Color32 = rgb(0x1e, 0x1e, 0x1e);
/// カード
pub const SURFACE: Color32 = rgb(0x29, 0x29, 0x29);
/// 入力欄
pub const FIELD: Color32 = rgb(0x1a, 0x1a, 0x1a);
pub const HOVER: Color32 = rgb(0x34, 0x34, 0x34);
pub const PRESSED: Color32 = rgb(0x40, 0x40, 0x40);
/// 操作部品の枠
pub const CONTROL_STROKE: Color32 = rgb(0x55, 0x55, 0x55);
/// プレビューの紙の外側
pub const CANVAS: Color32 = rgb(0x16, 0x16, 0x16);
pub const ACCENT: Color32 = rgb(0x37, 0x8e, 0xf0);
/// 標準ボタン・リンクの文字（暗い背景で読みやすい明るめの青）
pub const ACCENT_TEXT: Color32 = rgb(0x6c, 0xb0, 0xff);
/// 選択中の背景
pub const SELECTED: Color32 = rgb(0x1d, 0x35, 0x52);
pub const OK: Color32 = rgb(0x4c, 0xc2, 0x8f);
pub const WARN: Color32 = rgb(0xf0, 0xa0, 0x3c);
pub const ERR: Color32 = rgb(0xf2, 0x5c, 0x5c);
pub const INFO: Color32 = rgb(0x6c, 0xb0, 0xff);
pub const RINSHO: Color32 = rgb(0x6a, 0xb0, 0xff);
pub const SOUSAKU: Color32 = rgb(0xbf, 0x96, 0xf5);

// --- 大きさ ---

pub const CONTROL_HEIGHT: f32 = 36.0;
pub const ROW_HEIGHT: f32 = 44.0;
pub const RADIUS: u8 = 8;
pub const CARD_RADIUS: u8 = 12;

/// 色を背景用に薄くする（ステータスラベル・メッセージストリップの地色）。
pub fn tint(c: Color32) -> Color32 {
    Color32::from_rgba_unmultiplied(c.r(), c.g(), c.b(), 38)
}

/// 名票（プレビュー）用のフォント。PDF と同じ明朝体。
pub fn card_font(size: f32) -> FontId {
    FontId::new(size, FontFamily::Name("mincho".into()))
}

/// 追加フォント（作り直すときのために覚えておく）
static EXTRA: Mutex<Vec<meihyo_core::FontFile>> = Mutex::new(Vec::new());

/// フォントを設定する。名票は 同梱の IPAex明朝 → 追加フォント の順（PDF と同じ順）。
/// 画面の文字は IPAexゴシック → 追加フォント の順。
/// OS のフォントは使わない。どれにもない記号（▶ など）だけ egui 同梱のフォントで補う。
pub fn set_fonts(ctx: &egui::Context, extra: &[meihyo_core::FontFile]) {
    *EXTRA.lock().unwrap() = extra.to_vec();
    let no_hinting = || FontTweak {
        // ヒンティング（線を画素に合わせる処理）を使うと、明朝体の細い横線が消えるので切る
        hinting: Some(false),
        ..Default::default()
    };
    let mut fonts = FontDefinitions::default();
    let fallbacks = fonts.families.get(&FontFamily::Proportional).cloned().unwrap_or_default();
    fonts
        .font_data
        .insert("mincho".into(), Arc::new(FontData::from_static(meihyo_core::FONT_BYTES).tweak(no_hinting())));
    fonts
        .font_data
        .insert("gothic".into(), Arc::new(FontData::from_static(GOTHIC_BYTES).tweak(no_hinting())));
    let mut extra_names = Vec::new();
    for (i, f) in extra.iter().enumerate() {
        let name = format!("extra{i}");
        fonts.font_data.insert(name.clone(), Arc::new(FontData::from_owned(f.bytes.as_ref().clone()).tweak(no_hinting())));
        extra_names.push(name);
    }
    let chain = |first: &str| {
        std::iter::once(first.to_string())
            .chain(extra_names.iter().cloned())
            .chain(fallbacks.iter().cloned())
            .collect::<Vec<_>>()
    };
    fonts.families.insert(FontFamily::Name("mincho".into()), chain("mincho"));
    fonts.families.insert(FontFamily::Proportional, chain("gothic"));
    fonts.families.insert(FontFamily::Monospace, chain("gothic"));
    ctx.set_fonts(fonts);
}

pub fn install(ctx: &egui::Context) {
    set_fonts(ctx, &[]);

    ctx.all_styles_mut(|style| {
        style.text_styles = [
            (TextStyle::Heading, FontId::proportional(20.0)),
            (TextStyle::Body, FontId::proportional(14.5)),
            (TextStyle::Button, FontId::proportional(14.5)),
            (TextStyle::Small, FontId::proportional(12.0)),
            (TextStyle::Monospace, FontId::monospace(13.5)),
        ]
        .into();

        let s = &mut style.spacing;
        s.item_spacing = egui::vec2(8.0, 8.0);
        s.button_padding = egui::vec2(14.0, 8.0);
        s.interact_size.y = CONTROL_HEIGHT;
        s.window_margin = Margin::same(16);
        s.combo_height = 300.0;

        let v = &mut style.visuals;
        *v = egui::Visuals::dark();
        v.panel_fill = PAGE;
        v.window_fill = SURFACE;
        v.extreme_bg_color = FIELD;
        v.faint_bg_color = rgb(0x2e, 0x2e, 0x2e);
        // 文字は本文の色にそろえる（入力欄・チェックボックス・ボタン）。青文字は透明ボタンとリンクだけ
        v.override_text_color = Some(INK);
        v.hyperlink_color = ACCENT_TEXT;
        v.selection.bg_fill = SELECTED;
        // 入力欄のフォーカス枠・選択中の文字
        v.selection.stroke = Stroke::new(2.0, ACCENT);
        v.window_stroke = Stroke::new(1.0, LINE);
        v.window_corner_radius = CornerRadius::same(CARD_RADIUS);
        v.window_shadow = Shadow { offset: [0, 8], blur: 32, spread: 0, color: Color32::from_black_alpha(140) };
        v.popup_shadow = Shadow { offset: [0, 4], blur: 16, spread: 0, color: Color32::from_black_alpha(120) };
        v.menu_corner_radius = CornerRadius::same(RADIUS);
        v.text_cursor.stroke = Stroke::new(2.0, ACCENT);

        let w = &mut v.widgets;
        let radius = CornerRadius::same(RADIUS);
        // ラベルなど（操作できないもの）は本文の色
        w.noninteractive.bg_fill = SURFACE;
        w.noninteractive.bg_stroke = Stroke::new(1.0, LINE);
        w.noninteractive.fg_stroke = Stroke::new(1.0, INK);
        w.noninteractive.corner_radius = radius;
        // 標準ボタン: 枠付き（Fiori の Standard ボタン）。ホバーで枠が青くなる
        for (state, fill, stroke, fg) in [
            (&mut w.inactive, SURFACE, Stroke::new(1.0, CONTROL_STROKE), ACCENT_TEXT),
            (&mut w.hovered, HOVER, Stroke::new(1.0, ACCENT_TEXT), ACCENT_TEXT),
            (&mut w.active, PRESSED, Stroke::new(1.0, ACCENT), INK),
            (&mut w.open, HOVER, Stroke::new(1.0, ACCENT_TEXT), ACCENT_TEXT),
        ] {
            state.bg_fill = fill;
            state.weak_bg_fill = fill;
            state.bg_stroke = stroke;
            state.fg_stroke = Stroke::new(1.5, fg);
            state.corner_radius = radius;
            state.expansion = 0.0;
        }
    });
}

// ==========================================
// 部品
// ==========================================

/// カード（Fiori の Card）。見出しは `card_header` で付ける。
pub fn card() -> egui::Frame {
    egui::Frame::new()
        .fill(SURFACE)
        .stroke(Stroke::new(1.0, LINE))
        .corner_radius(CornerRadius::same(CARD_RADIUS))
        .shadow(Shadow { offset: [0, 1], blur: 6, spread: 0, color: Color32::from_black_alpha(60) })
        .inner_margin(Margin::same(16))
}

/// 強調ボタン（青の塗り・白文字）。その画面でいちばん大事な操作に 1 つだけ使う。
pub fn primary(text: &str) -> egui::Button<'static> {
    egui::Button::new(RichText::new(text).color(Color32::WHITE).strong())
        .fill(ACCENT)
        .stroke(Stroke::NONE)
        .corner_radius(CornerRadius::same(RADIUS))
        .min_size(egui::vec2(0.0, CONTROL_HEIGHT))
}

/// 透明ボタン（枠なし・青文字）。シェルバーやツールバーの補助的な操作に使う。
pub fn ghost(text: &str) -> egui::Button<'static> {
    egui::Button::new(RichText::new(text).color(ACCENT_TEXT))
        .fill(Color32::TRANSPARENT)
        .stroke(Stroke::NONE)
        .min_size(egui::vec2(0.0, CONTROL_HEIGHT))
}

/// 見出し＋説明の 2 行タイル（Fiori の Generic Tile 風）。
pub fn big_button(title: &str, detail: &str) -> egui::Button<'static> {
    let mut job = egui::text::LayoutJob::default();
    job.append(title, 0.0, egui::TextFormat::simple(FontId::proportional(15.5), INK));
    job.append("\n", 0.0, egui::TextFormat::simple(FontId::proportional(8.0), INK));
    job.append(detail, 0.0, egui::TextFormat::simple(FontId::proportional(12.5), MUTED));
    egui::Button::new(job)
        .fill(rgb(0x30, 0x30, 0x30))
        .corner_radius(CornerRadius::same(CARD_RADIUS))
        .min_size(egui::vec2(0.0, 68.0))
}

/// ステータスラベル（Fiori の Object Status / Info Label）。薄い地色＋色文字の角丸四角。
/// `filled` なら塗りつぶし（要修正など、強く目立たせたいとき）。
pub fn tag(ui: &mut egui::Ui, text: &str, color: Color32, filled: bool) {
    let (fill, fg) = if filled { (color, rgb(0x14, 0x14, 0x14)) } else { (tint(color), color) };
    // 親の高さに引き伸ばされないよう、文字の大きさで描く
    let galley = ui.painter().layout_no_wrap(text.to_string(), FontId::proportional(12.0), fg);
    let (rect, _) = ui.allocate_exact_size(galley.size() + egui::vec2(12.0, 4.0), egui::Sense::hover());
    ui.painter().rect_filled(rect, CornerRadius::same(4), fill);
    ui.painter().galley(rect.min + egui::vec2(6.0, 2.0), galley, fg);
}

/// カードの見出し（タイトル＋補足＋区切り線）。
pub fn section_title(ui: &mut egui::Ui, title: &str, note: &str) {
    ui.label(RichText::new(title).size(16.0).strong());
    if !note.is_empty() {
        ui.label(RichText::new(note).size(12.5).color(MUTED));
    }
    ui.add_space(4.0);
    let r = ui.available_rect_before_wrap();
    ui.painter().hline(r.x_range(), r.top(), Stroke::new(1.0, LINE));
    ui.add_space(10.0);
}

/// メッセージストリップ（Fiori の Message Strip）。色付きの枠と薄い地色、先頭に種類の印。
pub fn notice(ui: &mut egui::Ui, color: Color32, text: impl Into<String>) {
    egui::Frame::new()
        .fill(tint(color))
        .stroke(Stroke::new(1.0, color.gamma_multiply(0.6)))
        .corner_radius(CornerRadius::same(RADIUS))
        .inner_margin(Margin::symmetric(12, 8))
        .show(ui, |ui| {
            ui.set_width(ui.available_width());
            ui.horizontal_wrapped(|ui| {
                // 種類の印（丸の中に記号）
                let (rect, _) = ui.allocate_exact_size(egui::vec2(18.0, 18.0), egui::Sense::hover());
                let painter = ui.painter();
                let c = rect.center();
                let dark = rgb(0x14, 0x14, 0x14);
                painter.circle_filled(c, 9.0, color);
                if color == OK {
                    // チェック（絵文字にならないよう線で描く）
                    let pts = vec![c + egui::vec2(-4.0, 0.0), c + egui::vec2(-1.0, 3.0), c + egui::vec2(4.5, -3.5)];
                    painter.add(egui::Shape::line(pts, Stroke::new(2.0, dark)));
                } else {
                    let mark = if color == INFO { "i" } else { "!" };
                    painter.text(c, egui::Align2::CENTER_CENTER, mark, FontId::proportional(12.5), dark);
                }
                ui.label(RichText::new(text.into()).color(INK));
            });
        });
}

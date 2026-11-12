//! `meihyo_core::Op`（PDF と同じ描画命令）を画面に描く。

use eframe::egui::{self, Color32, Pos2, Rect, RichText, Sense, Shape, Stroke};
use meihyo_core::{Adjustments, Entry, Field, Op, BOLD_WIDTH_RATIO, USE_BOLD};

use crate::theme;

/// PDF 座標（pt・左下原点）→ 画面座標。
#[derive(Clone, Copy)]
pub struct View {
    pub rect: Rect,
    /// 画面左上に来る PDF 座標
    pub left: f32,
    pub top: f32,
    /// 1pt あたりの画面ポイント
    pub scale: f32,
}

impl View {
    pub fn to_screen(&self, x: f32, y: f32) -> Pos2 {
        self.rect.min + egui::vec2((x - self.left) * self.scale, (self.top - y) * self.scale)
    }
}

/// 画面上の 1 文字（当たり判定用）。
pub struct GlyphHit {
    /// 調整前のマス
    pub cell: Rect,
    /// 調整後の字の位置（おおよそ）
    pub drawn: Rect,
    pub ch: char,
    pub field: Field,
}

pub struct Style {
    pub ink: Color32,
    /// 強調する文字（欄・文字）と色
    pub highlight: Option<(Field, char, Color32)>,
}

impl Default for Style {
    fn default() -> Self {
        Style { ink: Color32::BLACK, highlight: None }
    }
}

pub fn paint_ops(painter: &egui::Painter, view: &View, ops: &[Op], style: &Style) -> Vec<GlyphHit> {
    let (asc, desc) = meihyo_core::em_box_ratio();
    let mut hits = Vec::new();
    for op in ops {
        match op {
            Op::Glyph { ch, x, y, size, angle, cell, field } => {
                let color = match style.highlight {
                    Some((f, c, color)) if f == *field && c == *ch => color,
                    _ => style.ink,
                };
                let theta = angle.unwrap_or(0.0);
                // 回転時は回転後の座標系で (0, -size/4) ずらす（PDF と同じ）
                let d = if angle.is_some() { size / 4.0 } else { 0.0 };
                let (sin, cos) = theta.to_radians().sin_cos();
                let (ox, oy) = (x + d * sin, y - d * cos);
                text(painter, view, &ch.to_string(), ox, oy, *size, theta, color);

                let cell_rect = Rect::from_two_pos(
                    view.to_screen(cell.0, cell.1 + asc * size),
                    view.to_screen(cell.0 + size, cell.1 - desc * size),
                );
                // 実際に描かれた字の範囲（回転した字は、回転後の四隅を囲む四角）
                let width = meihyo_core::char_width(*ch, *size);
                let drawn = [(0.0, -desc * size), (width, -desc * size), (0.0, asc * size), (width, asc * size)]
                    .into_iter()
                    .map(|(lx, ly)| view.to_screen(ox + lx * cos - ly * sin, oy + lx * sin + ly * cos))
                    .fold(Rect::NOTHING, |r, p| r.union(Rect::from_min_max(p, p)));
                hits.push(GlyphHit { cell: cell_rect, drawn, ch: *ch, field: *field });
            }
            Op::Text { text: s, x, y, size } => text(painter, view, s, *x, *y, *size, 0.0, style.ink),
            Op::Image { path, x, y, w, h } => {
                let rect = Rect::from_two_pos(view.to_screen(*x, y + h), view.to_screen(x + w, *y));
                match image_texture(painter.ctx(), path) {
                    Some(tex) => {
                        painter.image(tex.id(), rect, Rect::from_min_max(Pos2::ZERO, Pos2::new(1.0, 1.0)), Color32::WHITE);
                    }
                    None => {
                        painter.rect_filled(rect, 0.0, Color32::from_gray(235));
                    }
                }
            }
            Op::Line { x1, y1, x2, y2, width, gray, dash } => {
                let g = (gray * 255.0) as u8;
                let stroke = Stroke::new(width * view.scale, Color32::from_gray(g));
                let pts = [view.to_screen(*x1, *y1), view.to_screen(*x2, *y2)];
                match dash {
                    Some((on, off)) => {
                        painter.extend(Shape::dashed_line(&pts, stroke, on * view.scale, off * view.scale));
                    }
                    None => {
                        painter.line_segment(pts, stroke);
                    }
                }
            }
        }
    }
    hits
}

/// 画面の大きさに縮めた写真（読み込みは 1 回だけ）。
fn image_texture(ctx: &egui::Context, path: &std::path::Path) -> Option<egui::TextureHandle> {
    let id = egui::Id::NULL.with(("copybook_image", path));
    if let Some(cached) = ctx.data(|d| d.get_temp::<Option<egui::TextureHandle>>(id)) {
        return cached;
    }
    let tex = image::open(path).ok().map(|img| {
        let img = img.thumbnail(1600, 1600).to_rgba8();
        let size = [img.width() as usize, img.height() as usize];
        let color = egui::ColorImage::from_rgba_unmultiplied(size, img.as_raw());
        ctx.load_texture(path.to_string_lossy(), color, egui::TextureOptions::LINEAR)
    });
    ctx.data_mut(|d| d.insert_temp(id, tex.clone()));
    tex
}

/// ベースライン左端 (x, y) から、反時計回り `theta` 度で文字列を描く。
#[allow(clippy::too_many_arguments)]
fn text(painter: &egui::Painter, view: &View, s: &str, x: f32, y: f32, size: f32, theta: f32, color: Color32) {
    let px = size * view.scale;
    if px < 1.0 {
        return;
    }
    let galley = painter.layout_no_wrap(s.to_string(), theme::card_font(px), color);
    // 文字列の左上からベースラインまでの距離（pt）
    let baseline = galley
        .rows
        .first()
        .and_then(|r| r.row.glyphs.first().map(|g| r.pos.y + g.pos.y))
        .unwrap_or(px * 0.88)
        / view.scale;
    let (sin, cos) = theta.to_radians().sin_cos();
    let top_left = view.to_screen(x - baseline * sin, y + baseline * cos);
    let angle = -theta.to_radians();

    if USE_BOLD {
        // 輪郭を太らせる代わりに、少しずらして重ね描きする
        let r = size * BOLD_WIDTH_RATIO * view.scale * 0.5;
        if r >= 0.3 {
            for (dx, dy) in [(r, 0.0), (-r, 0.0), (0.0, r), (0.0, -r)] {
                let shape = egui::epaint::TextShape::new(top_left + egui::vec2(dx, dy), galley.clone(), color)
                    .with_angle(angle);
                painter.add(shape);
            }
        }
    }
    painter.add(egui::epaint::TextShape::new(top_left, galley, color).with_angle(angle));
}

/// 拡大率と表示位置（プレビューごとに保持）。
#[derive(Clone, Copy)]
struct Zoom {
    zoom: f32,
    pan: egui::Vec2,
}

impl Default for Zoom {
    fn default() -> Self {
        Zoom { zoom: 1.0, pan: egui::Vec2::ZERO }
    }
}

pub struct PreviewOut {
    /// 押された文字（欄, 文字）
    pub glyph: Option<(Field, char)>,
    /// 全画面ボタンが押された
    pub fullscreen: bool,
    /// 紙の位置と倍率（上に重ねて描くとき用）
    pub view: Option<View>,
    /// 表示している範囲（はみ出さないように描くとき用）
    pub clip: Rect,
    /// ドラッグせずに押された位置
    pub clicked_at: Option<Pos2>,
    /// カーソルの位置（ドラッグ中は None）
    pub hover_at: Option<Pos2>,
}

/// まだ拡大率が決まっていなければ、`zoom` 倍・上端寄せで始める（直接入力の画面用）。
pub fn initial_zoom(ui: &egui::Ui, id_salt: &str, zoom: f32, pan: egui::Vec2) {
    let id = ui.make_persistent_id(id_salt);
    if ui.data(|d| d.get_temp::<Zoom>(id)).is_none() {
        ui.data_mut(|d| d.insert_temp(id, Zoom { zoom, pan }));
    }
}

/// `point`（画面座標）が表示範囲の外なら、見える位置まで表示を動かす。
pub fn keep_in_view(ui: &egui::Ui, id_salt: &str, point: Pos2, clip: Rect) {
    let id = ui.make_persistent_id(id_salt);
    let inner = clip.shrink(60.0);
    if inner.contains(point) || !inner.is_positive() {
        return;
    }
    let mut z: Zoom = ui.data(|d| d.get_temp(id)).unwrap_or_default();
    z.pan += inner.clamp(point) - point;
    ui.data_mut(|d| d.insert_temp(id, z));
    ui.ctx().request_repaint();
}

impl Default for PreviewOut {
    fn default() -> Self {
        PreviewOut { glyph: None, fullscreen: false, view: None, clip: Rect::NOTHING, clicked_at: None, hover_at: None }
    }
}

/// 拡大・移動できるプレビュー。`page` は描く範囲の大きさ（pt）。
/// ホイールで拡大縮小、ドラッグで移動、ダブルクリックで全体表示に戻る。
/// `pick_glyphs` が true なら、文字を押すとその文字を返す（位置調整へ移るため）。
pub fn zoom_preview(ui: &mut egui::Ui, id_salt: &str, ops: &[Op], page: egui::Vec2, dark: bool, fullscreen_button: bool, pick_glyphs: bool) -> PreviewOut {
    let id = ui.make_persistent_id(id_salt);
    let mut z: Zoom = ui.data(|d| d.get_temp(id)).unwrap_or_default();
    let mut out = PreviewOut::default();

    // --- 操作ボタン ---
    let width = ui.available_width();
    let text_color = if dark { Color32::from_gray(220) } else { theme::INK };
    ui.horizontal_wrapped(|ui| {
        ui.set_max_width(width);
        ui.spacing_mut().button_padding = egui::vec2(10.0, 4.0);
        if ui.button("－").on_hover_text("縮小").clicked() {
            z.zoom = (z.zoom / 1.25).max(0.5);
        }
        ui.label(RichText::new(format!("{:>4.0}%", z.zoom * 100.0)).color(text_color).monospace());
        if ui.button("＋").on_hover_text("拡大").clicked() {
            z.zoom = (z.zoom * 1.25).min(12.0);
        }
        if ui.button("全体").on_hover_text("全体を表示（ダブルクリックでも戻ります）").clicked() {
            z = Zoom::default();
        }
        if fullscreen_button && ui.button("全画面").on_hover_text("画面いっぱいに表示").clicked() {
            out.fullscreen = true;
        }
    });
    ui.label(RichText::new("ホイールで拡大・ドラッグで移動").size(12.0).color(if dark { Color32::from_gray(160) } else { theme::MUTED }));

    let (rect, response) = ui.allocate_exact_size(egui::vec2(width, ui.available_height()), Sense::click_and_drag());
    let fit = (rect.width() / page.x).min(rect.height() / page.y) * 0.96;

    // ホイール（Ctrl+ホイール・ピンチも可）で、カーソル位置を中心に拡大縮小
    if response.hovered() {
        let (scroll, pinch) = ui.input(|i| (i.smooth_scroll_delta.y, i.zoom_delta()));
        let factor = (scroll * 0.0018).exp() * pinch;
        if (factor - 1.0).abs() > 1e-4 {
            let new = (z.zoom * factor).clamp(0.5, 12.0);
            if let Some(pointer) = response.hover_pos() {
                let anchor = pointer - (rect.center() + z.pan);
                z.pan -= anchor * (new / z.zoom - 1.0);
            }
            z.zoom = new;
        }
    }
    if response.dragged() {
        z.pan += response.drag_delta();
        ui.ctx().set_cursor_icon(egui::CursorIcon::Grabbing);
    }
    if response.double_clicked() {
        z = Zoom::default();
    }
    ui.data_mut(|d| d.insert_temp(id, z));

    let scale = fit * z.zoom;
    let paper = Rect::from_center_size(rect.center() + z.pan, page * scale);
    let painter = ui.painter_at(rect);
    let bg = if dark { Color32::from_gray(38) } else { theme::CANVAS };
    painter.rect_filled(rect, 8.0, bg);
    painter.add(egui::epaint::Shadow { offset: [0, 3], blur: 14, spread: 0, color: Color32::from_black_alpha(45) }.as_shape(paper, 2.0));
    painter.rect_filled(paper, 2.0, Color32::WHITE);

    let view = View { rect: paper, left: 0.0, top: page.y, scale };
    let hits = paint_ops(&painter, &view, ops, &Style::default());
    out.view = Some(view);
    out.clip = rect;
    out.clicked_at = response.clicked().then(|| response.interact_pointer_pos()).flatten();
    out.hover_at = (!response.dragged()).then(|| response.hover_pos()).flatten();
    if !pick_glyphs {
        if response.hovered() && !response.dragged() {
            ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
        }
        return out;
    }

    if let Some(pos) = response.hover_pos() {
        if let Some(hit) = hits.iter().find(|h| h.cell.union(h.drawn).contains(pos)) {
            painter.rect_stroke(hit.drawn.expand(1.0), 2.0, Stroke::new(1.5, theme::ACCENT), egui::StrokeKind::Outside);
            let response = if response.dragged() {
                response.clone()
            } else {
                response.clone().on_hover_text(format!("「{}」（{}）— 押すと位置を調整できます", hit.ch, hit.field.label()))
            };
            if response.clicked() {
                out.glyph = Some((hit.field, hit.ch));
            }
        } else if !response.dragged() && response.hovered() {
            ui.ctx().set_cursor_icon(egui::CursorIcon::Grab);
        }
    }
    out
}

/// 名票 1 枚（A4 の左半分）の拡大できるプレビュー。
pub fn card_preview(ui: &mut egui::Ui, id_salt: &str, entry: &Entry, adj: &Adjustments) -> PreviewOut {
    let ops = meihyo_core::page(entry, None, false, adj);
    let (w, h) = meihyo_core::card_size(entry.kind);
    zoom_preview(ui, id_salt, &ops, egui::vec2(w, h), false, true, true)
}

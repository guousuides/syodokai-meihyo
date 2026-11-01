//! PDF 全体の確認（印刷されるページ＝ A4 に 2 人ずつ・新入生は 3 人ずつ を、すべて並べて見る）。

use eframe::egui::{self, Color32, RichText, Sense, Stroke};

use crate::app::App;
use crate::render::{self, Style, View};
use crate::theme;

pub struct State {
    /// 横に並べるページ数
    pub columns: usize,
}

impl Default for State {
    fn default() -> Self {
        State { columns: 2 }
    }
}

pub fn show(app: &mut App, ui: &mut egui::Ui) {
    let Some(doc) = &app.doc else { return };
    let kind = doc.sheet.kind;
    let per_page = meihyo_core::per_page(kind);
    let n = doc.entries.len();
    let pages = n.div_ceil(per_page);

    // --- ツールバー ---
    ui.horizontal(|ui| {
        ui.label(RichText::new("PDF 全体の確認").size(18.0).strong());
        ui.add_space(8.0);
        ui.label(
            RichText::new(format!("「まとめて 1 つの PDF」で出力される {pages} ページ（A4・{per_page} 人ずつ）・{n} 名"))
                .color(theme::MUTED),
        );
        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
            for c in [3, 2, 1] {
                if ui.selectable_label(app.print.columns == c, format!("{c} 列")).clicked() {
                    app.print.columns = c;
                }
            }
            ui.label(RichText::new("表示：").color(theme::MUTED));
        });
    });
    ui.label(RichText::new("ページを押すと、そのページを全画面で拡大して確認できます。オレンジの枠は要確認の人です。").size(13.0).color(theme::MUTED));
    ui.add_space(8.0);

    let mut open = None;
    let columns = app.print.columns;
    egui::ScrollArea::vertical().auto_shrink(false).show(ui, |ui| {
        let gap = 20.0;
        let cell_w = (ui.available_width() - gap * (columns as f32 - 1.0)) / columns as f32;
        for row in 0..pages.div_ceil(columns) {
            ui.horizontal_top(|ui| {
                ui.spacing_mut().item_spacing.x = gap;
                for p in row * columns..((row + 1) * columns).min(pages) {
                    let first = p * per_page;
                    let range = first..(first + per_page).min(n);
                    let caption = 26.0;
                    let (card_w, h) = meihyo_core::card_size(kind);
                    let w = card_w * per_page as f32;
                    let scale = cell_w / w;
                    let (rect, response) = ui.allocate_exact_size(egui::vec2(cell_w, h * scale + caption), Sense::click());
                    if !ui.is_rect_visible(rect) {
                        continue;
                    }
                    // 見えているページだけ描画命令を作る（人数が多くても重くならないように）
                    let (ops, _, _) = meihyo_core::print_page(&doc.entries[range.clone()], &app.adj);
                    let painter = ui.painter_at(rect);
                    // 見出し：ページ番号と名前
                    let names = doc.entries[range.clone()].iter().map(|e| e.name.as_str()).collect::<Vec<_>>().join("・");
                    painter.text(
                        rect.min,
                        egui::Align2::LEFT_TOP,
                        format!("{} / {pages} ページ　{names}", p + 1),
                        egui::FontId::proportional(13.0),
                        theme::MUTED,
                    );
                    let paper = egui::Rect::from_min_size(rect.min + egui::vec2(0.0, caption), egui::vec2(cell_w, h * scale));
                    painter.rect_filled(paper, 2.0, Color32::WHITE);
                    render::paint_ops(&painter, &View { rect: paper, left: 0.0, top: h, scale }, &ops, &Style::default());
                    // 要確認の人の名票をオレンジで囲む
                    for (k, i) in range.clone().enumerate() {
                        if !doc.issues[i].is_empty() {
                            // 個人・合作・新入生とも左から順に並ぶ
                            let slot = k;
                            let r = egui::Rect::from_min_size(
                                paper.min + egui::vec2(slot as f32 * card_w * scale, 0.0),
                                egui::vec2(card_w * scale, h * scale),
                            );
                            painter.rect_stroke(r.shrink(2.0), 2.0, Stroke::new(2.5, theme::WARN), egui::StrokeKind::Inside);
                        }
                    }
                    if response.hovered() {
                        painter.rect_stroke(paper, 2.0, Stroke::new(2.0, theme::ACCENT), egui::StrokeKind::Outside);
                        ui.ctx().set_cursor_icon(egui::CursorIcon::PointingHand);
                    }
                    if response.clicked() {
                        open = Some(first);
                    }
                }
            });
            ui.add_space(gap);
        }
    });

    if let Some(i) = open {
        app.selected = i;
        app.enter_fullscreen(&ui.ctx().clone());
        app.fullscreen = Some(true);
    }
}

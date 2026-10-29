//! 各画面。

pub mod adjust;
pub mod fonts;
pub mod overview;
pub mod review;
pub mod table;

use eframe::egui::{self, Color32, CornerRadius, FontId, Pos2, Stroke};
use meihyo_core::{Entry, Issue, Severity, HALF_WIDTH, PAGE_HEIGHT};

use crate::theme;

/// プレビュー欄の幅。拡大して見られるので、高さに合わせた幅より少し広めにとる。
pub fn preview_width(avail: egui::Vec2) -> f32 {
    ((avail.y - 80.0) * HALF_WIDTH / PAGE_HEIGHT * 1.25).clamp(300.0, avail.x * 0.42)
}

/// 右詰めで小さなタグを描き、使った幅を返す。
pub fn paint_tag(painter: &egui::Painter, right: Pos2, text: &str, color: Color32, filled: bool) -> f32 {
    let galley = painter.layout_no_wrap(text.to_string(), FontId::proportional(12.0), if filled { Color32::WHITE } else { color });
    let size = galley.size() + egui::vec2(14.0, 4.0);
    let rect = egui::Rect::from_min_size(right - egui::vec2(size.x, size.y / 2.0), size);
    if filled {
        painter.rect_filled(rect, CornerRadius::same(9), color);
    } else {
        painter.rect_stroke(rect, CornerRadius::same(9), Stroke::new(1.0, color), egui::StrokeKind::Inside);
    }
    painter.galley(rect.min + egui::vec2(7.0, 2.0), galley, color);
    size.x
}

/// 臨書/創作・再提出・要確認のタグを右から並べる。
pub fn paint_entry_tags(painter: &egui::Painter, mut right: Pos2, entry: &Entry, issues: &[Issue]) {
    let errors = issues.iter().filter(|i| i.severity == Severity::Error).count();
    let warnings = issues.len() - errors;
    if errors > 0 {
        right.x -= paint_tag(painter, right, &format!("要修正 {errors}"), theme::ERR, true) + 6.0;
    } else if warnings > 0 {
        right.x -= paint_tag(painter, right, &format!("確認 {warnings}"), theme::WARN, false) + 6.0;
    } else {
        right.x -= paint_tag(painter, right, "OK", theme::OK, false) + 6.0;
    }
    if !entry.resubmission.is_empty() {
        let label = if entry.resubmission == "再提出" { "再提出".to_string() } else { format!("再提出 {}", entry.resubmission) };
        right.x -= paint_tag(painter, right, &label, theme::ACCENT, false) + 6.0;
    }
    if entry.is_rinsho() {
        paint_tag(painter, right, "臨書", theme::RINSHO, false);
    } else {
        paint_tag(painter, right, "創作", theme::SOUSAKU, false);
    }
}

/// チェック結果の一覧。
pub fn issue_list(ui: &mut egui::Ui, issues: &[Issue]) {
    if issues.is_empty() {
        theme::notice(ui, theme::OK, theme::OK_SOFT, "問題は見つかりませんでした");
        return;
    }
    for issue in issues {
        let (fg, bg, mark) = match issue.severity {
            Severity::Error => (theme::ERR, theme::ERR_SOFT, "要修正"),
            Severity::Warning => (theme::WARN, theme::WARN_SOFT, "確認"),
        };
        theme::notice(ui, fg, bg, format!("【{mark}】{}：{}", issue.column, issue.message));
    }
}

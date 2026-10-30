//! 各画面。

pub mod adjust;
pub mod direct;
pub mod fonts;
pub mod overview;
pub mod print;
pub mod review;
pub mod table;
pub mod template;

use eframe::egui::{self, Color32, CornerRadius, FontId, Pos2};
use meihyo_core::{Entry, Issue, Severity, HALF_WIDTH, PAGE_HEIGHT};

use crate::theme;

/// プレビュー欄の幅。拡大して見られるので、高さに合わせた幅より少し広めにとる。
pub fn preview_width(avail: egui::Vec2) -> f32 {
    ((avail.y - 80.0) * HALF_WIDTH / PAGE_HEIGHT * 1.25).clamp(300.0, avail.x * 0.42)
}

/// 右詰めで小さなタグを描き、使った幅を返す。
pub fn paint_tag(painter: &egui::Painter, right: Pos2, text: &str, color: Color32, filled: bool) -> f32 {
    // Fiori の Object Status（薄い地色＋色文字）。filled なら塗りつぶし。
    let fg = if filled { Color32::from_rgb(0x14, 0x14, 0x14) } else { color };
    let galley = painter.layout_no_wrap(text.to_string(), FontId::proportional(12.0), fg);
    let size = galley.size() + egui::vec2(12.0, 4.0);
    let rect = egui::Rect::from_min_size(right - egui::vec2(size.x, size.y / 2.0), size);
    painter.rect_filled(rect, CornerRadius::same(4), if filled { color } else { theme::tint(color) });
    painter.galley(rect.min + egui::vec2(6.0, 2.0), galley, fg);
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
    if entry.is_freshman() {
        paint_tag(painter, right, "新入生", theme::SOUSAKU, false);
    } else if entry.is_rinsho() {
        paint_tag(painter, right, "臨書", theme::RINSHO, false);
    } else {
        paint_tag(painter, right, "創作", theme::SOUSAKU, false);
    }
}

/// チェック結果の一覧。
pub fn issue_list(ui: &mut egui::Ui, issues: &[Issue]) {
    if issues.is_empty() {
        theme::notice(ui, theme::OK, "問題は見つかりませんでした");
        return;
    }
    for issue in issues {
        let (fg, mark) = match issue.severity {
            Severity::Error => (theme::ERR, "要修正"),
            Severity::Warning => (theme::WARN, "確認"),
        };
        theme::notice(ui, fg, format!("【{mark}】{}：{}", issue.column, issue.message));
    }
}

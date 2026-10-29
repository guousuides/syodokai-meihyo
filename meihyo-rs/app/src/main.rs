// リリースビルドで Windows のコンソール窓を出さない
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod app;
mod fonts;
mod render;
mod theme;
mod views;

fn main() -> eframe::Result {
    let icon = eframe::icon_data::from_png_bytes(include_bytes!("../assets/icon.png")).expect("アイコンが壊れています");
    let options = eframe::NativeOptions {
        viewport: eframe::egui::ViewportBuilder::default()
            .with_title("名票作成")
            .with_inner_size([1320.0, 860.0])
            .with_min_inner_size([980.0, 640.0])
            .with_icon(icon),
        ..Default::default()
    };
    eframe::run_native(
        "名票作成",
        options,
        Box::new(|cc| {
            theme::install(&cc.egui_ctx);
            let mut app = app::App::new(&cc.egui_ctx);
            // exe に CSV をドラッグ＆ドロップして起動したとき
            if let Some(path) = std::env::args_os().nth(1) {
                app.open_path(path.into());
            }
            Ok(Box::new(app))
        }),
    )
}

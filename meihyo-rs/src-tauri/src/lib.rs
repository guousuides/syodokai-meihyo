use std::path::PathBuf;
use std::sync::Mutex;

use meihyo_core::Entry;
use serde::Serialize;
use tauri::{AppHandle, Manager, State};

#[derive(Default)]
struct AppState {
    entries: Mutex<Vec<Entry>>,
}

/// 一覧表示用の要約。
#[derive(Serialize)]
struct Summary {
    name: String,
    department_year: String,
    work_info: String,
    rinsho: bool,
    resubmission: String,
}

/// 画面で使うフォント本体。PDF と同じものを返すので見た目が一致する。
#[tauri::command]
fn font() -> tauri::ipc::Response {
    tauri::ipc::Response::new(meihyo_core::FONT_BYTES.to_vec())
}

#[tauri::command]
fn load_csv(data: Vec<u8>, state: State<AppState>) -> Result<Vec<Summary>, String> {
    let entries = meihyo_core::parse_csv(&data)?;
    if entries.is_empty() {
        return Err("CSV にデータが 1 件もありません。".into());
    }
    let summaries = entries
        .iter()
        .map(|e| Summary {
            name: e.name.clone(),
            department_year: e.department_year.clone(),
            work_info: e.work_info.clone(),
            rinsho: e.is_rinsho(),
            resubmission: e.resubmission.clone(),
        })
        .collect();
    *state.entries.lock().unwrap() = entries;
    Ok(summaries)
}

#[tauri::command]
fn preview(index: usize, state: State<AppState>) -> Result<String, String> {
    let entries = state.entries.lock().unwrap();
    let entry = entries.get(index).ok_or("指定された名票がありません。")?;
    Ok(meihyo_core::preview_svg(entry))
}

/// 全員分を 1 つの PDF に保存する。保存先を返す（キャンセル時は None）。
#[tauri::command]
async fn export_combined(app: AppHandle) -> Result<Option<String>, String> {
    let entries = app.state::<AppState>().entries.lock().unwrap().clone();
    let pdf = meihyo_core::combined_pdf(&entries)?;
    let Some(path) = choose_combined_path(&app)? else {
        return Ok(None);
    };
    std::fs::write(&path, pdf).map_err(|e| format!("保存に失敗しました: {e}"))?;
    Ok(Some(path.display().to_string()))
}

/// 1 人 1 ファイルで保存する。保存先フォルダを返す（キャンセル時は None）。
#[tauri::command]
async fn export_individual(app: AppHandle) -> Result<Option<String>, String> {
    let entries = app.state::<AppState>().entries.lock().unwrap().clone();
    let Some(dir) = choose_individual_dir(&app)? else {
        return Ok(None);
    };
    std::fs::create_dir_all(&dir).map_err(|e| format!("フォルダを作れませんでした: {e}"))?;
    for entry in &entries {
        let pdf = meihyo_core::individual_pdf(entry)?;
        std::fs::write(dir.join(entry.file_name()), pdf)
            .map_err(|e| format!("{} の保存に失敗しました: {e}", entry.name))?;
    }
    Ok(Some(dir.display().to_string()))
}

// --- 保存先の決め方 ---
// デスクトップ: ダイアログで選ぶ。
// iOS: アプリの「書類」フォルダに保存する（「ファイル」アプリから開ける）。

#[cfg(desktop)]
fn choose_combined_path(app: &AppHandle) -> Result<Option<PathBuf>, String> {
    use tauri_plugin_dialog::DialogExt;
    app.dialog()
        .file()
        .set_title("PDF の保存先")
        .set_file_name("名票.pdf")
        .add_filter("PDF", &["pdf"])
        .blocking_save_file()
        .map(|p| p.into_path().map_err(|e| e.to_string()))
        .transpose()
}

#[cfg(desktop)]
fn choose_individual_dir(app: &AppHandle) -> Result<Option<PathBuf>, String> {
    use tauri_plugin_dialog::DialogExt;
    app.dialog()
        .file()
        .set_title("PDF を保存するフォルダ（中に nameplate フォルダを作ります）")
        .blocking_pick_folder()
        .map(|p| p.into_path().map(|d| d.join("nameplate")).map_err(|e| e.to_string()))
        .transpose()
}

#[cfg(mobile)]
fn choose_combined_path(app: &AppHandle) -> Result<Option<PathBuf>, String> {
    Ok(Some(documents(app)?.join("名票.pdf")))
}

#[cfg(mobile)]
fn choose_individual_dir(app: &AppHandle) -> Result<Option<PathBuf>, String> {
    Ok(Some(documents(app)?.join("nameplate")))
}

#[cfg(mobile)]
fn documents(app: &AppHandle) -> Result<PathBuf, String> {
    app.path().document_dir().map_err(|e| e.to_string())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .manage(AppState::default())
        .invoke_handler(tauri::generate_handler![
            font,
            load_csv,
            preview,
            export_combined,
            export_individual
        ])
        .run(tauri::generate_context!())
        .expect("アプリの起動に失敗しました");
}

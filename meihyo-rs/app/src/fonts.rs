//! 追加フォントの保存と、PC 内のフォント探し。
//!
//! 追加したフォントはアプリの設定フォルダ（fonts/）にコピーして使う。
//! 元のファイルを消したり PC を移ったりしても同じ見た目になるように。

use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex};

use meihyo_core::FontFile;

pub struct Store {
    dir: Option<PathBuf>,
    /// (表示名, fonts/ 内のファイル名)。並び順が優先順。
    pub list: Vec<(String, String)>,
}

impl Store {
    pub fn load(config_dir: Option<&Path>) -> (Self, Option<String>) {
        let dir = config_dir.map(|d| d.join("fonts"));
        let list = dir
            .as_ref()
            .and_then(|d| std::fs::read_to_string(d.join("fonts.txt")).ok())
            .map(|s| {
                s.lines()
                    .filter_map(|l| l.split_once('\t'))
                    .map(|(n, f)| (n.to_string(), f.to_string()))
                    .collect()
            })
            .unwrap_or_default();
        let store = Store { dir, list };
        let error = store.apply().err();
        (store, error)
    }

    fn save(&self) -> Result<(), String> {
        let Some(dir) = &self.dir else { return Ok(()) };
        let body: String = self.list.iter().map(|(n, f)| format!("{n}\t{f}\n")).collect();
        std::fs::write(dir.join("fonts.txt"), body).map_err(|e| format!("フォント設定を保存できませんでした: {e}"))
    }

    pub fn files(&self) -> Vec<FontFile> {
        let Some(dir) = &self.dir else { return Vec::new() };
        self.list
            .iter()
            .filter_map(|(name, file)| {
                let bytes = std::fs::read(dir.join(file)).ok()?;
                Some(FontFile { name: name.clone(), bytes: Arc::new(bytes) })
            })
            .collect()
    }

    /// PDF 側（meihyo_core）に反映する。画面側は呼び出し元で theme::set_fonts する。
    pub fn apply(&self) -> Result<(), String> {
        meihyo_core::set_fallbacks(self.files())
    }

    /// フォントファイルを追加する。追加した名前を返す。
    pub fn add(&mut self, path: &Path) -> Result<String, String> {
        let dir = self.dir.clone().ok_or("設定フォルダが見つかりません。")?;
        let bytes = std::fs::read(path).map_err(|e| format!("ファイルを読めませんでした: {e}"))?;
        let info = meihyo_core::inspect(&bytes)?;
        if let Some(reason) = info.unsupported {
            return Err(format!("「{}」は使えません。{reason}", info.name));
        }
        if self.list.iter().any(|(n, _)| n == &info.name) {
            return Err(format!("「{}」はもう追加されています。", info.name));
        }
        std::fs::create_dir_all(&dir).map_err(|e| e.to_string())?;
        let ext = path.extension().and_then(|e| e.to_str()).unwrap_or("ttf").to_lowercase();
        let file = format!("font{}.{ext}", (0..).find(|i| !dir.join(format!("font{i}.{ext}")).exists()).unwrap());
        std::fs::write(dir.join(&file), &bytes).map_err(|e| format!("フォントをコピーできませんでした: {e}"))?;
        self.list.push((info.name.clone(), file));
        self.save()?;
        self.apply()?;
        Ok(info.name)
    }

    pub fn remove(&mut self, i: usize) -> Result<(), String> {
        let (_, file) = self.list.remove(i);
        if let Some(dir) = &self.dir {
            let _ = std::fs::remove_file(dir.join(file));
        }
        self.save()?;
        self.apply()
    }

    pub fn move_up(&mut self, i: usize) -> Result<(), String> {
        if i > 0 {
            self.list.swap(i - 1, i);
        }
        self.save()?;
        self.apply()
    }
}

// ==========================================
// PC 内のフォント探し
// ==========================================

pub struct Found {
    pub path: PathBuf,
    pub name: String,
    pub covers: Vec<char>,
    pub unsupported: Option<String>,
}

#[derive(Default)]
pub struct Search {
    pub running: bool,
    pub done: usize,
    pub total: usize,
    pub results: Vec<Found>,
    /// 探した文字
    pub chars: Vec<char>,
}

fn font_dirs() -> Vec<PathBuf> {
    let mut dirs = Vec::new();
    if cfg!(windows) {
        let windir = std::env::var_os("WINDIR").map(PathBuf::from).unwrap_or_else(|| "C:\\Windows".into());
        dirs.push(windir.join("Fonts"));
        if let Some(local) = std::env::var_os("LOCALAPPDATA") {
            dirs.push(PathBuf::from(local).join("Microsoft\\Windows\\Fonts"));
        }
    } else if cfg!(target_os = "macos") {
        dirs.extend(["/System/Library/Fonts", "/Library/Fonts"].map(PathBuf::from));
        if let Some(home) = std::env::var_os("HOME") {
            dirs.push(PathBuf::from(home).join("Library/Fonts"));
        }
    } else {
        dirs.extend(["/usr/share/fonts", "/usr/local/share/fonts"].map(PathBuf::from));
        if let Some(home) = std::env::var_os("HOME") {
            dirs.push(PathBuf::from(home).join(".local/share/fonts"));
        }
    }
    dirs
}

fn font_files(dir: &Path, out: &mut Vec<PathBuf>) {
    let Ok(entries) = std::fs::read_dir(dir) else { return };
    for e in entries.flatten() {
        let p = e.path();
        if p.is_dir() {
            font_files(&p, out);
        } else if p
            .extension()
            .and_then(|x| x.to_str())
            .is_some_and(|x| matches!(x.to_lowercase().as_str(), "ttf" | "otf" | "ttc"))
        {
            out.push(p);
        }
    }
}

/// 別スレッドで PC 内のフォントを調べ、`chars` のどれかを含むものを集める。
pub fn start_search(state: Arc<Mutex<Search>>, chars: Vec<char>, ctx: eframe::egui::Context) {
    {
        let mut s = state.lock().unwrap();
        *s = Search { running: true, chars: chars.clone(), ..Default::default() };
    }
    std::thread::spawn(move || {
        let mut files = Vec::new();
        for d in font_dirs() {
            font_files(&d, &mut files);
        }
        state.lock().unwrap().total = files.len();
        for path in files {
            if let Ok(bytes) = std::fs::read(&path) {
                let covers = meihyo_core::covers(&bytes, &chars);
                if !covers.is_empty() {
                    if let Ok(info) = meihyo_core::inspect(&bytes) {
                        state.lock().unwrap().results.push(Found { path, name: info.name, covers, unsupported: info.unsupported });
                    }
                }
            }
            state.lock().unwrap().done += 1;
            ctx.request_repaint();
        }
        let mut s = state.lock().unwrap();
        // 多くの字を含む順、同じなら明朝体を先に（名票の字形に近いので）
        s.results.sort_by_key(|f| {
            let mincho = f.name.contains("明朝") || f.name.to_lowercase().contains("mincho");
            (f.unsupported.is_some(), std::cmp::Reverse(f.covers.len()), !mincho)
        });
        s.running = false;
        ctx.request_repaint();
    });
}

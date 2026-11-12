//! アプリ全体の状態と、上部バー・左メニュー・下部ステータスなどの枠組み。

use std::path::PathBuf;
use std::time::{Duration, Instant};

use eframe::egui::{self, Color32, CornerRadius, Margin, RichText, Sense, Stroke};
use meihyo_core::{Adjustments, CardKind, Entry, Issue, Severity, Sheet};

use crate::fonts;
use crate::theme;
use crate::views;

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Mode {
    Overview,
    Print,
    Direct,
    Review,
    Table,
    Adjust,
    Template,
    Fonts,
}

/// この秒数以内の編集は、元に戻すときに 1 回の操作としてまとめる。
const UNDO_GROUP_SECONDS: f32 = 0.8;
/// 元に戻せる回数。
const UNDO_LIMIT: usize = 100;

/// 開いている CSV。
pub struct Doc {
    pub sheet: Sheet,
    pub path: Option<PathBuf>,
    pub dirty: bool,
    pub entries: Vec<Entry>,
    pub issues: Vec<Vec<Issue>>,
    /// チェックに使うテンプレート（App が設定の変更に合わせて更新する）
    pub template: meihyo_core::Template,
    /// 元に戻す・やり直す
    undo: Vec<Sheet>,
    redo: Vec<Sheet>,
    /// 直近の編集のあとの内容
    last: Sheet,
    last_edit: Instant,
}

impl Doc {
    pub fn new(sheet: Sheet, path: Option<PathBuf>) -> Self {
        let last = sheet.clone();
        let mut doc = Doc {
            sheet,
            path,
            dirty: false,
            entries: Vec::new(),
            issues: Vec::new(),
            template: Default::default(),
            undo: Vec::new(),
            redo: Vec::new(),
            last,
            last_edit: Instant::now(),
        };
        doc.refresh();
        doc
    }

    /// 表から名票データとチェック結果を作り直す。
    pub fn refresh(&mut self) {
        self.entries = self.sheet.entries();
        self.issues = self.entries.iter().map(|e| meihyo_core::review(e, &self.template)).collect();
    }

    /// 編集したときに呼ぶ。
    pub fn edited(&mut self) {
        self.dirty = true;
        self.refresh();
        if self.sheet == self.last {
            return;
        }
        // 続けて入力している間は 1 回の操作としてまとめる
        if self.undo.is_empty() || self.last_edit.elapsed().as_secs_f32() > UNDO_GROUP_SECONDS {
            self.undo.push(self.last.clone());
            if self.undo.len() > UNDO_LIMIT {
                self.undo.remove(0);
            }
        }
        self.redo.clear();
        self.last = self.sheet.clone();
        self.last_edit = Instant::now();
    }

    pub fn can_undo(&self) -> bool {
        !self.undo.is_empty()
    }

    pub fn can_redo(&self) -> bool {
        !self.redo.is_empty()
    }

    /// `back` なら元に戻す、そうでなければやり直す。
    fn step_history(&mut self, back: bool) {
        let popped = if back { self.undo.pop() } else { self.redo.pop() };
        let Some(sheet) = popped else { return };
        let current = std::mem::replace(&mut self.sheet, sheet);
        if back {
            self.redo.push(current);
        } else {
            self.undo.push(current);
        }
        self.last = self.sheet.clone();
        // 次の入力は別の操作として記録する
        self.last_edit = Instant::now() - std::time::Duration::from_secs_f32(UNDO_GROUP_SECONDS + 1.0);
        self.dirty = true;
        self.refresh();
    }

    pub fn title(&self) -> String {
        self.path
            .as_ref()
            .and_then(|p| p.file_name())
            .map(|n| n.to_string_lossy().into_owned())
            .unwrap_or_else(|| "新しい CSV".into())
    }

    pub fn errors(&self, row: usize) -> usize {
        self.issues[row].iter().filter(|i| i.severity == Severity::Error).count()
    }

    pub fn people_with_issues(&self) -> usize {
        self.issues.iter().filter(|i| !i.is_empty()).count()
    }
}

#[derive(Clone, Copy, PartialEq)]
pub enum StatusKind {
    Ok,
    Error,
    Info,
}

pub struct Status {
    pub kind: StatusKind,
    pub text: String,
    pub at: Instant,
}

/// 保存していない変更があるときに確認してから行う操作。
#[derive(Clone)]
enum Pending {
    Open(Option<PathBuf>),
    New(CardKind),
    Close,
}

pub struct App {
    pub doc: Option<Doc>,
    pub adj: Adjustments,
    adj_path: Option<PathBuf>,
    pub mode: Mode,
    /// 選択中の人（行番号）
    pub selected: usize,
    pub status: Option<Status>,
    pub review: views::review::State,
    pub table: views::table::State,
    pub print: views::print::State,
    pub overview: views::overview::State,
    /// 開いた CSV の列が作成モードと合わないときの確認（その CSV らしい種類）
    kind_prompt: Option<CardKind>,
    pub adjust: views::adjust::State,
    pub direct: views::direct::State,
    pub fonts: fonts::Store,
    pub fonts_view: views::fonts::State,
    /// 全画面プレビュー中か（true なら 2 人分の印刷イメージ）
    pub fullscreen: Option<bool>,
    /// 作成モード（true なら合作）。左のメニューで切り替える
    pub kind: CardKind,
    pending: Option<Pending>,
    allow_close: bool,
}

impl App {
    pub fn new(ctx: &egui::Context) -> Self {
        let config_dir = directories::ProjectDirs::from("jp", "syodokai", "meihyo").map(|d| d.config_dir().to_path_buf());
        Self::with_config(ctx, config_dir)
    }

    /// `config_dir` が None なら設定を読み書きしない（テスト用）。
    pub fn with_config(ctx: &egui::Context, config_dir: Option<PathBuf>) -> Self {
        let adj_path = config_dir.as_ref().map(|d| d.join("adjustments.json"));
        let mut status = None;
        theme::install(ctx);
        let (fonts, font_error) = fonts::Store::load(config_dir.as_deref());
        crate::theme::set_fonts(ctx, &fonts.files());
        if let Some(e) = font_error {
            status = Some(Status { kind: StatusKind::Error, text: e, at: Instant::now() });
        }
        let adj = match adj_path.as_ref().and_then(|p| std::fs::read_to_string(p).ok()) {
            Some(json) => Adjustments::from_json(&json).unwrap_or_else(|e| {
                status = Some(Status { kind: StatusKind::Error, text: e, at: Instant::now() });
                Adjustments::default()
            }),
            None => Adjustments::default(),
        };
        App {
            doc: None,
            adj,
            adj_path,
            mode: Mode::Overview,
            selected: 0,
            status,
            review: Default::default(),
            table: Default::default(),
            print: Default::default(),
            overview: Default::default(),
            kind_prompt: None,
            adjust: Default::default(),
            direct: Default::default(),
            fonts,
            fonts_view: Default::default(),
            fullscreen: None,
            kind: CardKind::Personal,
            pending: None,
            allow_close: false,
        }
    }

    pub fn ok(&mut self, text: impl Into<String>) {
        self.status = Some(Status { kind: StatusKind::Ok, text: text.into(), at: Instant::now() });
    }
    pub fn error(&mut self, text: impl Into<String>) {
        self.status = Some(Status { kind: StatusKind::Error, text: text.into(), at: Instant::now() });
    }
    pub fn info(&mut self, text: impl Into<String>) {
        self.status = Some(Status { kind: StatusKind::Info, text: text.into(), at: Instant::now() });
    }

    /// 文字調整の値を保存する（変更のたびに自動で呼ぶ）。
    pub fn save_adjustments(&mut self) {
        let Some(path) = &self.adj_path else { return };
        let result = path
            .parent()
            .map(std::fs::create_dir_all)
            .transpose()
            .and_then(|_| std::fs::write(path, self.adj.to_json()));
        if let Err(e) = result {
            self.error(format!("文字調整を保存できませんでした: {e}"));
        }
    }

    pub fn enter_fullscreen(&mut self, ctx: &egui::Context) {
        self.fullscreen = Some(false);
        ctx.send_viewport_cmd(egui::ViewportCommand::Fullscreen(true));
    }

    fn exit_fullscreen(&mut self, ctx: &egui::Context) {
        self.fullscreen = None;
        ctx.send_viewport_cmd(egui::ViewportCommand::Fullscreen(false));
    }

    /// 全画面プレビュー。← → で人を送り、Esc で戻る。
    fn fullscreen_view(&mut self, ui: &mut egui::Ui) {
        let Some(two_up) = self.fullscreen else { return };
        let Some(doc) = &self.doc else {
            self.exit_fullscreen(&ui.ctx().clone());
            return;
        };
        let n = doc.entries.len();
        // 印刷イメージは 1 ページに並ぶ人数ずつ（個人・合作は 2 人、新入生は 3 人）
        let per_page = meihyo_core::per_page(doc.sheet.kind);
        let step = if two_up { per_page } else { 1 };
        let first = if two_up { self.selected / per_page * per_page } else { self.selected };
        let mut close = ui.input(|i| i.key_pressed(egui::Key::Escape));
        let mut next = None;
        let mut toggle = false;
        let mut glyph = None;

        egui::CentralPanel::default()
            .frame(egui::Frame::new().fill(theme::CANVAS).inner_margin(Margin::same(16)))
            .show(ui, |ui| {
                ui.horizontal(|ui| {
                    let light = |t: String| RichText::new(t).color(theme::INK);
                    if ui.add_enabled(first > 0, egui::Button::new("◀  前へ")).clicked() {
                        next = Some(first.saturating_sub(step));
                    }
                    let names = if two_up {
                        doc.entries[first..(first + per_page).min(n)].iter().map(|e| e.name.as_str()).collect::<Vec<_>>().join("・")
                    } else {
                        doc.entries[first].name.clone()
                    };
                    ui.label(light(format!("{}　{} / {n}", names, first + 1)).size(18.0));
                    if ui.add_enabled(first + step < n, egui::Button::new("次へ  ▶")).clicked() {
                        next = Some(first + step);
                    }
                    ui.add_space(16.0);
                    // 暗い背景なので、選ばれていない方は明るい文字にする
                    let choice = |on: bool, t: &str| RichText::new(t).color(if on { theme::ACCENT_TEXT } else { theme::INK });
                    if ui.selectable_label(!two_up, choice(!two_up, "1 人分")).clicked() && two_up {
                        toggle = true;
                    }
                    let print_label = format!("印刷イメージ（A4・{per_page} 人）");
                    if ui.selectable_label(two_up, choice(two_up, &print_label)).clicked() && !two_up {
                        toggle = true;
                    }
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        if ui.button("閉じる（Esc）").clicked() {
                            close = true;
                        }
                    });
                });
                ui.add_space(8.0);
                let (ops, page) = if two_up {
                    let (ops, w, h) = meihyo_core::print_page(&doc.entries[first..(first + per_page).min(n)], &self.adj);
                    (ops, egui::vec2(w, h))
                } else {
                    let (w, h) = meihyo_core::card_size(doc.sheet.kind);
                    (meihyo_core::page(&doc.entries[first], None, false, &self.adj), egui::vec2(w, h))
                };
                let id = if two_up { "full_two" } else { "full_one" };
                glyph = crate::render::zoom_preview(ui, id, &ops, page, true, false, true).glyph;
            });

        if ui.input(|i| i.key_pressed(egui::Key::ArrowRight)) && first + step < n {
            next = Some(first + step);
        }
        if ui.input(|i| i.key_pressed(egui::Key::ArrowLeft)) && first > 0 {
            next = Some(first.saturating_sub(step));
        }
        if let Some(i) = next {
            self.selected = i;
        }
        if toggle {
            self.fullscreen = Some(!two_up);
        }
        if let Some((field, ch)) = glyph {
            self.adjust.select(field, ch);
            self.mode = Mode::Adjust;
            close = true;
        }
        if close {
            self.exit_fullscreen(&ui.ctx().clone());
        }
    }

    /// 追加フォントを変えたあとに呼ぶ（画面のフォントとチェック結果を作り直す）。
    pub fn fonts_changed(&mut self, ctx: &egui::Context, result: Result<(), String>) {
        crate::theme::set_fonts(ctx, &self.fonts.files());
        if let Some(doc) = &mut self.doc {
            doc.refresh();
        }
        match result {
            Ok(()) => self.ok("フォントの設定を変更しました。"),
            Err(e) => self.error(e),
        }
    }

    pub fn font_added(&mut self, ctx: &egui::Context, result: Result<String, String>) {
        match result {
            Ok(name) => {
                self.fonts_changed(ctx, Ok(()));
                self.ok(format!("「{name}」を追加しました。"));
            }
            Err(e) => self.error(e),
        }
    }

    pub fn adjustments_path(&self) -> Option<&PathBuf> {
        self.adj_path.as_ref()
    }

    pub fn selected_entry(&self) -> Option<&Entry> {
        self.doc.as_ref().and_then(|d| d.entries.get(self.selected))
    }

    // --- ファイル操作 ---

    fn is_dirty(&self) -> bool {
        self.doc.as_ref().is_some_and(|d| d.dirty)
    }

    fn request(&mut self, action: Pending) {
        if self.is_dirty() {
            self.pending = Some(action);
        } else {
            self.run(action);
        }
    }

    fn run(&mut self, action: Pending) {
        match action {
            Pending::Open(path) => self.open(path),
            Pending::New(kind) => {
                // 白紙の名票は直接入力の画面で 1 枚目を用意する
                self.kind = kind;
                self.new_document(kind);
                self.mode = Mode::Direct;
                self.info(format!("新しい CSV（{}）を作りました。名票の文字を押して入力してください。", kind.label()));
            }
            Pending::Close => {
                self.allow_close = true;
            }
        }
    }

    /// 空の CSV（その種類の名票で使う列だけ）を用意する。
    pub fn new_document(&mut self, kind: CardKind) {
        let sheet = Sheet {
            headers: kind.columns().iter().map(|s| s.to_string()).collect(),
            rows: Vec::new(),
            kind,
            base_dir: None,
        };
        self.doc = Some(Doc::new(sheet, None));
        self.selected = 0;
        self.table = Default::default();
    }

    pub fn open_path(&mut self, path: PathBuf) {
        self.open(Some(path));
    }

    pub fn open_dialog(&mut self) {
        self.request(Pending::Open(None));
    }

    fn open(&mut self, path: Option<PathBuf>) {
        let path = match path {
            Some(p) => p,
            None => match rfd::FileDialog::new().set_title("CSV を開く").add_filter("CSV", &["csv"]).pick_file() {
                Some(p) => p,
                None => return,
            },
        };
        let result = std::fs::read(&path)
            .map_err(|e| format!("ファイルを読めませんでした: {e}"))
            .and_then(|b| Sheet::parse(&b));
        match result {
            Ok(sheet) => {
                let mut sheet = sheet;
                // 法帖コピーの写真は CSV と同じフォルダ（か、その中の img）から探す
                sheet.base_dir = path.parent().map(|p| p.to_path_buf());
                let guess = sheet.guess_kind();
                self.kind_prompt = (guess != self.kind).then_some(guess);
                // 左のメニューの作成モード（個人／合作／新入生）で読み込む
                sheet.set_kind(self.kind);
                let doc = Doc::new(sheet, Some(path));
                let n = doc.entries.len();
                let flagged = doc.people_with_issues();
                self.doc = Some(doc);
                self.selected = 0;
                self.table = Default::default();
                if flagged > 0 {
                    self.info(format!("{n} 名分を読み込みました。要確認が {flagged} 名います（レビューで確認できます）。"));
                } else {
                    self.ok(format!("{n} 名分を読み込みました。"));
                }
            }
            Err(e) => self.error(e),
        }
    }

    pub fn save(&mut self, save_as: bool) -> bool {
        let Some(doc) = &mut self.doc else { return false };
        let path = match (&doc.path, save_as) {
            (Some(p), false) => p.clone(),
            _ => {
                let name = doc.path.as_ref().and_then(|p| p.file_name()).map(|n| n.to_string_lossy().into_owned());
                match rfd::FileDialog::new()
                    .set_title("CSV を保存")
                    .set_file_name(name.unwrap_or_else(|| "名票.csv".into()))
                    .add_filter("CSV", &["csv"])
                    .save_file()
                {
                    Some(p) => p,
                    None => return false,
                }
            }
        };
        match std::fs::write(&path, doc.sheet.to_csv()) {
            Ok(()) => {
                doc.path = Some(path.clone());
                doc.dirty = false;
                let dir = path.parent().map(|p| p.to_path_buf());
                if doc.sheet.base_dir != dir {
                    doc.sheet.base_dir = dir;
                    doc.last.base_dir = doc.sheet.base_dir.clone();
                    doc.refresh();
                }
                self.ok(format!("保存しました（UTF-8）：{}", path.display()));
                true
            }
            Err(e) => {
                self.error(format!("保存できませんでした: {e}"));
                false
            }
        }
    }

    // --- 画面の枠組み ---

    /// シェルバー（Fiori の Shell Bar）: 製品名・開いているファイル・主な操作。
    fn top_bar(&mut self, ui: &mut egui::Ui) {
        egui::Panel::top("shell")
            .exact_size(52.0)
            .frame(egui::Frame::new().fill(theme::SHELL).inner_margin(Margin::symmetric(16, 0)))
            .show(ui, |ui| {
                ui.horizontal_centered(|ui| {
                    ui.label(RichText::new("名票作成").size(16.0).strong());
                    if let Some(doc) = &self.doc {
                        ui.label(RichText::new("/").color(theme::LINE));
                        ui.label(RichText::new(doc.title()).color(theme::MUTED));
                        if doc.sheet.kind != CardKind::Personal {
                            theme::tag(ui, doc.sheet.kind.label(), theme::SOUSAKU, false);
                        }
                        if doc.dirty {
                            theme::tag(ui, "未保存", theme::WARN, false);
                        }
                    }
                    ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                        let has_doc = self.doc.is_some();
                        let dirty = self.is_dirty();
                        // 保存するものがあるときだけ強調ボタンにする
                        let save = if dirty { theme::primary("保存  Ctrl+S") } else { egui::Button::new("保存  Ctrl+S") };
                        if ui.add_enabled(has_doc && dirty, save).on_hover_text("Ctrl+S").clicked() {
                            self.save(false);
                        }
                        if ui.add_enabled(has_doc, theme::ghost("名前を付けて保存…")).on_hover_text("Ctrl+Shift+S").clicked() {
                            self.save(true);
                        }
                        if ui.add(theme::ghost("開く…")).on_hover_text("Ctrl+O").clicked() {
                            self.open_dialog();
                        }
                        let can_redo = self.doc.as_ref().is_some_and(Doc::can_redo);
                        if ui.add_enabled(can_redo, theme::ghost("やり直す")).on_hover_text("Ctrl+Y").clicked() {
                            self.history(false);
                        }
                        let can_undo = self.doc.as_ref().is_some_and(Doc::can_undo);
                        if ui.add_enabled(can_undo, theme::ghost("元に戻す")).on_hover_text("Ctrl+Z").clicked() {
                            self.history(true);
                        }
                        ui.menu_button(RichText::new("新規").color(theme::ACCENT_TEXT), |ui| {
                            if ui.button("個人の名票").clicked() {
                                self.request(Pending::New(CardKind::Personal));
                            }
                            if ui.button("合作の名票（団体名で出品）").clicked() {
                                self.request(Pending::New(CardKind::Group));
                            }
                            if ui.button("新入生の名票（A4 横に 3 人）").clicked() {
                                self.request(Pending::New(CardKind::Freshman));
                            }
                            if ui.button("法帖コピー（写真入り・A4 縦に 1 人）").clicked() {
                                self.request(Pending::New(CardKind::Copybook));
                            }
                        });
                    });
                });
            });
        let rect = ui.max_rect();
        ui.painter().hline(rect.x_range(), rect.top() - 0.5, Stroke::new(1.0, theme::LINE));
    }

    /// サイドナビ（Fiori の Side Navigation）: 作業と設定の 2 グループ。
    fn nav(&mut self, ui: &mut egui::Ui) {
        egui::Panel::left("nav")
            .exact_size(220.0)
            .resizable(false)
            .frame(egui::Frame::new().fill(theme::SHELL).inner_margin(Margin { left: 10, right: 10, top: 14, bottom: 12 }))
            .show(ui, |ui| {
                // 作成モード（個人／合作／新入生）の切り替え
                ui.label(RichText::new("作成モード").size(12.0).strong().color(theme::MUTED));
                ui.add_space(2.0);
                let current = self.doc.as_ref().map(|d| d.sheet.kind).unwrap_or(self.kind);
                let mut switch = None;
                let kinds = [
                    ("個人", CardKind::Personal, "学部・学年で出品する名票"),
                    ("合作", CardKind::Group, "団体名で出品する名票（ふりがなに（）を付けない）"),
                    ("新入生", CardKind::Freshman, "新入生の名票（A4 横に 3 人。個人情報・作品名・コメント）"),
                    ("法帖コピー", CardKind::Copybook, "法帖コピー（A4 縦に 1 人。写真・作品情報・釈文・学部学年名前）"),
                ];
                for (i, pair) in kinds.chunks(2).enumerate() {
                if i > 0 {
                    ui.add_space(4.0);
                }
                ui.columns(2, |cols| {
                    for (col, &(label, g, hint)) in cols.iter_mut().zip(pair) {
                        // 文字を中央にそろえたボタン
                        let on = current == g;
                        let (rect, response) = col.allocate_exact_size(egui::vec2(col.available_width(), 34.0), Sense::click());
                        let radius = CornerRadius::same(theme::RADIUS);
                        let fill = if on { theme::ACCENT } else if response.hovered() { theme::HOVER } else { theme::SURFACE };
                        col.painter().rect_filled(rect, radius, fill);
                        if !on {
                            col.painter().rect_stroke(rect, radius, Stroke::new(1.0, theme::CONTROL_STROKE), egui::StrokeKind::Inside);
                        }
                        let color = if on { Color32::WHITE } else { theme::INK };
                        col.painter().text(rect.center(), egui::Align2::CENTER_CENTER, label, egui::FontId::proportional(14.5), color);
                        if response.on_hover_text(hint).on_hover_cursor(egui::CursorIcon::PointingHand).clicked() && !on {
                            switch = Some(g);
                        }
                    }
                });
                }
                if let Some(g) = switch {
                    self.kind = g;
                    if let Some(doc) = &mut self.doc {
                        doc.sheet.set_kind(g);
                        doc.edited();
                    }
                    self.direct = Default::default();
                }
                ui.add_space(12.0);

                let flagged = self.doc.as_ref().map(|d| d.people_with_issues()).unwrap_or(0);
                let count = self.doc.as_ref().map(|d| d.entries.len());
                let groups = [
                    (
                        "名票",
                        vec![
                            (Mode::Overview, "一覧・PDF 出力", count.map(|n| (format!("{n}"), theme::MUTED))),
                            (Mode::Print, "PDF 全体の確認", count.map(|n| (format!("{} 枚", n.div_ceil(meihyo_core::per_page(self.kind))), theme::MUTED))),
                            (Mode::Direct, "名票に直接入力", None),
                            (Mode::Review, "レビュー", (flagged > 0).then(|| (format!("{flagged}"), theme::WARN))),
                            (Mode::Table, "表で編集", None),
                        ],
                    ),
                    ("設定", vec![(Mode::Adjust, "文字の位置調整", None), (Mode::Template, "テンプレート", None), (Mode::Fonts, "フォント", None)]),
                ];
                for (title, items) in groups {
                    ui.add_space(4.0);
                    ui.label(RichText::new(title).size(12.0).strong().color(theme::MUTED));
                    ui.add_space(2.0);
                    for (mode, label, badge) in items {
                        if nav_item(ui, self.mode == mode, label, badge) {
                            self.mode = mode;
                        }
                    }
                    ui.add_space(10.0);
                }
            });
    }

    /// フッター（Fiori の Footer Bar）: 直近の結果を 1 行で出す。
    fn status_bar(&mut self, ui: &mut egui::Ui) {
        egui::Panel::bottom("status")
            .exact_size(36.0)
            .frame(egui::Frame::new().fill(theme::SHELL).inner_margin(Margin::symmetric(16, 0)))
            .show(ui, |ui| {
                ui.horizontal_centered(|ui| {
                    let (color, text) = match &self.status {
                        Some(s) => {
                            let color = match s.kind {
                                StatusKind::Ok => theme::OK,
                                StatusKind::Error => theme::ERR,
                                StatusKind::Info => theme::INFO,
                            };
                            let fade = s.kind != StatusKind::Error && s.at.elapsed() > Duration::from_secs(12);
                            (if fade { theme::MUTED } else { color }, s.text.clone())
                        }
                        None => (theme::MUTED, "CSV を開くか、ウィンドウにドラッグ＆ドロップしてください。".to_string()),
                    };
                    let (dot, _) = ui.allocate_exact_size(egui::vec2(8.0, 8.0), Sense::hover());
                    ui.painter().circle_filled(dot.center(), 4.0, color);
                    ui.label(RichText::new(text).size(13.0).color(if color == theme::MUTED { theme::MUTED } else { theme::INK }));
                });
            });
    }

    fn welcome(&mut self, ui: &mut egui::Ui) {
        ui.vertical_centered(|ui| {
            ui.add_space(ui.available_height() * 0.2);
            theme::card().show(ui, |ui| {
                ui.set_width(460.0);
                ui.vertical_centered(|ui| {
                    ui.add_space(8.0);
                    ui.label(RichText::new("名票を作りましょう").size(24.0).strong());
                    ui.add_space(6.0);
                    ui.label(RichText::new("Google フォームから書き出した CSV を開いてください。\nUTF-8・Shift_JIS のどちらでも読み込めます。").color(theme::MUTED));
                    ui.add_space(16.0);
                    if ui.add(theme::primary("  CSV ファイルを開く…  ").min_size(egui::vec2(220.0, 44.0))).clicked() {
                        self.open_dialog();
                    }
                    ui.add_space(6.0);
                    ui.label(RichText::new("ここにファイルをドラッグ＆ドロップしても開けます").size(12.5).color(theme::MUTED));
                    ui.add_space(10.0);
                    ui.horizontal(|ui| {
                        ui.label(RichText::new("白紙から作る：").color(theme::MUTED));
                        if ui.link("個人の名票").clicked() {
                            self.request(Pending::New(CardKind::Personal));
                        }
                        ui.label(RichText::new("／").color(theme::MUTED));
                        if ui.link("合作の名票").clicked() {
                            self.request(Pending::New(CardKind::Group));
                        }
                        ui.label(RichText::new("／").color(theme::MUTED));
                        if ui.link("新入生の名票").clicked() {
                            self.request(Pending::New(CardKind::Freshman));
                        }
                        ui.label(RichText::new("／").color(theme::MUTED));
                        if ui.link("法帖コピー").clicked() {
                            self.request(Pending::New(CardKind::Copybook));
                        }
                    });
                    ui.add_space(4.0);
                });
            });
        });
    }

    /// 開いた CSV が作成モードと合わないようなら、切り替えるか聞く。
    fn kind_modal(&mut self, ctx: &egui::Context) {
        let Some(guess) = self.kind_prompt else { return };
        let mut choice = None;
        egui::Modal::new(egui::Id::unique("kind_prompt")).show(ctx, |ui| {
            ui.set_width(440.0);
            theme::section_title(ui, "作成モードと CSV が合っていないようです", "");
            ui.label(format!("この CSV は「{}」の名票の列に見えます。今の作成モードは「{}」です。", guess.label(), self.kind.label()));
            ui.add_space(16.0);
            ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                if ui.button("このまま開く").clicked() {
                    choice = Some(false);
                }
                if ui.add(theme::primary(&format!("「{}」に切り替える", guess.label()))).clicked() {
                    choice = Some(true);
                }
            });
        });
        let Some(switch) = choice else { return };
        self.kind_prompt = None;
        if switch {
            // 今のモード用に足した列が残らないよう、ファイルから読み直す
            self.kind = guess;
            let path = self.doc.as_ref().and_then(|d| d.path.clone());
            self.open(path);
        }
    }

    /// 元に戻す（`back`）・やり直す。
    fn history(&mut self, back: bool) {
        let kind = self.kind;
        let Some(doc) = &mut self.doc else { return };
        doc.step_history(back);
        // 作成モードは履歴の対象にしない
        if doc.sheet.kind != kind {
            doc.sheet.set_kind(kind);
            doc.refresh();
        }
        self.selected = self.selected.min(doc.entries.len().saturating_sub(1));
    }

    fn confirm_modal(&mut self, ctx: &egui::Context) {
        let Some(action) = self.pending.clone() else { return };
        let mut choice = None;
        egui::Modal::new(egui::Id::unique("confirm")).show(ctx, |ui| {
            ui.set_width(400.0);
            theme::section_title(ui, "保存していない変更があります", "");
            ui.label("CSV の編集内容を保存しますか？");
            ui.add_space(16.0);
            ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                if ui.add(theme::ghost("キャンセル")).clicked() {
                    choice = Some(2);
                }
                if ui.button("保存しない").clicked() {
                    choice = Some(1);
                }
                if ui.add(theme::primary("保存する")).clicked() {
                    choice = Some(0);
                }
            });
        });
        match choice {
            Some(0) => {
                self.pending = None;
                if self.save(false) {
                    self.run(action);
                }
            }
            Some(1) => {
                self.pending = None;
                if let Some(doc) = &mut self.doc {
                    doc.dirty = false;
                }
                self.run(action);
            }
            Some(_) => self.pending = None,
            None => {}
        }
    }

    fn shortcuts(&mut self, ctx: &egui::Context) {
        use egui::Key;
        // Ctrl+Shift+S を先に見る（Ctrl+S と取り違えないように）
        if shortcut(ctx, Key::S, true) {
            if self.doc.is_some() {
                self.save(true);
            }
        } else if shortcut(ctx, Key::S, false) {
            if self.doc.is_some() {
                self.save(false);
            }
        }
        if shortcut(ctx, Key::O, false) {
            self.open_dialog();
        }
        if shortcut(ctx, Key::Z, false) {
            self.history(true);
        }
        if shortcut(ctx, Key::Y, false) || shortcut(ctx, Key::Z, true) {
            self.history(false);
        }
        let dropped = ctx.input(|i| i.raw.dropped_files.first().map(|f| f.path().to_path_buf()));
        if let Some(path) = dropped {
            self.request(Pending::Open(Some(path)));
        }
        // 閉じるときの確認
        if ctx.input(|i| i.viewport().close_requested()) && self.is_dirty() && !self.allow_close {
            ctx.send_viewport_cmd(egui::ViewportCommand::CancelClose);
            self.pending = Some(Pending::Close);
        }
        if self.allow_close {
            ctx.send_viewport_cmd(egui::ViewportCommand::Close);
        }
    }
}

/// Ctrl（Mac は ⌘）＋キーが押されたか。押されていればそのキー入力を使い切る。
/// 日本語入力（IME）がオンでも効くように、文字ではなくキーの位置（physical_key）でも判定する。
fn shortcut(ctx: &egui::Context, key: egui::Key, shift: bool) -> bool {
    ctx.input_mut(|i| {
        let pos = i.events.iter().position(|e| {
            matches!(e, egui::Event::Key { key: k, physical_key, pressed: true, modifiers, .. }
                if (*k == key || *physical_key == Some(key))
                    && modifiers.command && !modifiers.alt && modifiers.shift == shift)
        });
        pos.map(|p| i.events.remove(p)).is_some()
    })
}

impl eframe::App for App {
    fn ui(&mut self, ui: &mut egui::Ui, _frame: &mut eframe::Frame) {
        self.draw(ui);
    }
}

impl App {
    pub(crate) fn draw(&mut self, ui: &mut egui::Ui) {
        let ctx = ui.ctx().clone();
        self.shortcuts(&ctx);
        // テンプレートが変わったら、はみ出しのチェックをやり直す
        if let Some(doc) = &mut self.doc {
            if doc.template != self.adj.template {
                doc.template = self.adj.template;
                doc.refresh();
            }
        }
        if self.fullscreen.is_some() {
            self.fullscreen_view(ui);
            self.confirm_modal(&ctx);
        self.kind_modal(&ctx);
            return;
        }
        self.top_bar(ui);
        self.status_bar(ui);
        self.nav(ui);
        egui::CentralPanel::default()
            .frame(egui::Frame::new().fill(theme::PAGE).inner_margin(Margin::same(20)))
            .show(ui, |ui| {
                if self.mode == Mode::Adjust {
                    views::adjust::show(self, ui);
                } else if self.mode == Mode::Direct {
                    views::direct::show(self, ui);
                } else if self.mode == Mode::Template {
                    views::template::show(self, ui);
                } else if self.mode == Mode::Fonts {
                    views::fonts::show(self, ui);
                } else if self.doc.is_none() {
                    self.welcome(ui);
                } else {
                    match self.mode {
                        Mode::Overview => views::overview::show(self, ui),
                        Mode::Review => views::review::show(self, ui),
                        Mode::Table => views::table::show(self, ui),
                        Mode::Print => views::print::show(self, ui),
                        Mode::Adjust | Mode::Template | Mode::Fonts | Mode::Direct => unreachable!(),
                    }
                }
            });
        self.confirm_modal(&ctx);
        self.kind_modal(&ctx);
    }
}

/// サイドナビの 1 項目。選択中は青い地色と青文字、右端に件数（あれば）。
fn nav_item(ui: &mut egui::Ui, selected: bool, label: &str, badge: Option<(String, Color32)>) -> bool {
    let (rect, response) = ui.allocate_exact_size(egui::vec2(ui.available_width(), theme::ROW_HEIGHT - 4.0), Sense::click());
    response.widget_info(|| egui::WidgetInfo::labeled(egui::Role::Button, true, label));
    let painter = ui.painter();
    let radius = CornerRadius::same(theme::RADIUS);
    if selected {
        painter.rect_filled(rect, radius, theme::SELECTED);
    } else if response.hovered() {
        painter.rect_filled(rect, radius, theme::HOVER);
    }
    let color = if selected { theme::ACCENT_TEXT } else { theme::INK };
    painter.text(rect.left_center() + egui::vec2(12.0, 0.0), egui::Align2::LEFT_CENTER, label, egui::FontId::proportional(14.5), color);
    if let Some((text, color)) = badge {
        // 件数（Fiori の Counter）
        let galley = painter.layout_no_wrap(text, egui::FontId::proportional(11.5), color);
        let size = egui::vec2((galley.size().x + 12.0).max(22.0), 18.0);
        let pill = egui::Rect::from_center_size(rect.right_center() - egui::vec2(10.0 + size.x / 2.0, 0.0), size);
        painter.rect_filled(pill, CornerRadius::same(9), theme::tint(color));
        painter.galley(pill.center() - galley.size() / 2.0, galley, color);
    }
    ui.add_space(2.0);
    response.on_hover_cursor(egui::CursorIcon::PointingHand).clicked()
}

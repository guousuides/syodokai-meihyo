//! 画面の動作確認（実際のマウス・キーボードは使わず、設定ファイルにも触らない）。
//! `MEIHYO_SHOTS` にフォルダを指定すると、各画面の画像を保存する。

use eframe::egui;
use egui_kittest::kittest::Queryable;
use egui_kittest::Harness;
use meihyo_core::CardKind;

use crate::app::{App, Mode};

const FRESHMAN_CSV: &str = "タイムスタンプ,メールアドレス,Line名を教えてください！,再提出,学年,学部,名前,ふりがな,作品名,コメント\n\
2026/04/01,a@example.com,たろう,,一年,文学部,山田 太郎,やまだ たろう,飛,楽しかった\n\
2026/04/01,b@example.com,はな,,一年,法学部,鈴木花子,すずきはなこ,春,はじめて書きました\n\
2026/04/01,c@example.com,じろう,,二年,理学部,佐藤次郎,さとうじろう,夢,\n\
2026/04/01,d@example.com,みき,,一年,医学部,田中美紀,たなかみき,空,筆が楽しい\n";

type H<'a> = Harness<'a, Option<App>>;

fn harness<'a>() -> H<'a> {
    Harness::builder().with_size(egui::vec2(1320.0, 860.0)).allow_missing_glyphs().build_ui_state(
        |ui, state: &mut Option<App>| {
            let ctx = ui.ctx().clone();
            state.get_or_insert_with(|| App::with_config(&ctx, None)).draw(ui);
        },
        None,
    )
}

fn step(h: &mut H) {
    // カーソルの点滅で再描画が続くので、決まった回数だけ進める
    h.run_steps(6);
}

fn app<'b>(h: &'b mut H) -> &'b mut App {
    h.state_mut().as_mut().unwrap()
}

fn shot(h: &mut H, name: &str) {
    if let Ok(dir) = std::env::var("MEIHYO_SHOTS") {
        h.render().expect("描画").save(format!("{dir}/{name}.png")).expect("画像の保存");
    }
}

fn temp_csv(name: &str, text: &str) -> std::path::PathBuf {
    let path = std::env::temp_dir().join(format!("meihyo_test_{name}.csv"));
    std::fs::write(&path, text).unwrap();
    path
}

fn sample() -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../samples/sample_large.csv")
}

fn copybook_sample() -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../samples/copybook/copybook.csv")
}

#[test]
fn copybook_finds_photos_next_to_csv() {
    let mut h = harness();
    step(&mut h);
    app(&mut h).kind = CardKind::Copybook;
    app(&mut h).open_path(copybook_sample());
    step(&mut h);
    let doc = app(&mut h).doc.as_ref().unwrap();
    assert_eq!(doc.entries.len(), 2);
    assert!(doc.entries.iter().all(|e| e.image.is_some()), "写真が見つからない");
    assert_eq!(doc.entries[0].department_year, "政治経済学部二年　　田中　太郎");
    app(&mut h).mode = Mode::Review;
    step(&mut h);
    shot(&mut h, "copybook_photo");
}

#[test]
fn every_screen_in_every_kind() {
    for kind in CardKind::ALL {
        let mut h = harness();
        step(&mut h);
        app(&mut h).kind = kind;
        let (csv, name) = match kind {
            CardKind::Freshman => (temp_csv("all", FRESHMAN_CSV), "freshman"),
            CardKind::Group => (sample(), "group"),
            CardKind::Personal => (sample(), "personal"),
            CardKind::Copybook => (copybook_sample(), "copybook"),
        };
        app(&mut h).open_path(csv);
        step(&mut h);
        // 列が合わないときの確認が出ていれば閉じる
        if h.query_by_label("このまま開く").is_some() {
            h.get_by_label("このまま開く").click();
            step(&mut h);
        }
        for (mode, label) in [
            (Mode::Overview, "overview"),
            (Mode::Print, "print"),
            (Mode::Direct, "direct"),
            (Mode::Review, "review"),
            (Mode::Table, "table"),
            (Mode::Adjust, "adjust"),
            (Mode::Template, "template"),
            (Mode::Fonts, "fonts"),
        ] {
            app(&mut h).mode = mode;
            step(&mut h);
            shot(&mut h, &format!("{name}_{label}"));
        }
    }
}

#[test]
fn blank_card_in_every_kind() {
    for kind in CardKind::ALL {
        let mut h = harness();
        step(&mut h);
        app(&mut h).kind = kind;
        app(&mut h).mode = Mode::Direct;
        step(&mut h);
        assert_eq!(app(&mut h).doc.as_ref().unwrap().sheet.kind, kind);
        shot(&mut h, &format!("blank_{kind:?}"));
    }
}

#[test]
fn asks_when_csv_does_not_match_the_mode() {
    let mut h = harness();
    step(&mut h);
    app(&mut h).open_path(temp_csv("ask", FRESHMAN_CSV));
    step(&mut h);
    shot(&mut h, "kind_prompt");
    h.get_by_label("「新入生」に切り替える").click();
    step(&mut h);
    let a = app(&mut h);
    assert_eq!(a.kind, CardKind::Freshman);
    let doc = a.doc.as_ref().unwrap();
    assert_eq!(doc.entries[0].name, "山田太郎");
    assert_eq!(doc.entries[0].furigana, "（やまだたろう）");
    assert_eq!(doc.entries[0].department_year, "文学部一年");
}

#[test]
fn menu_buttons_switch_kind_and_screen() {
    let mut h = harness();
    step(&mut h);
    app(&mut h).open_path(sample());
    step(&mut h);
    h.get_by_label("PDF 全体の確認").click();
    step(&mut h);
    assert!(app(&mut h).mode == Mode::Print);
    h.get_by_label("テンプレート").click();
    step(&mut h);
    assert!(app(&mut h).mode == Mode::Template);
    h.get_by_label("既定に戻す").click();
    step(&mut h);
}

#[test]
fn undo_and_redo_restore_rows() {
    let mut h = harness();
    step(&mut h);
    app(&mut h).open_path(sample());
    step(&mut h);
    let before = app(&mut h).doc.as_ref().unwrap().sheet.rows.len();
    {
        let doc = app(&mut h).doc.as_mut().unwrap();
        doc.sheet.rows.remove(0);
        doc.edited();
    }
    step(&mut h);
    h.get_by_label("元に戻す").click();
    step(&mut h);
    assert_eq!(app(&mut h).doc.as_ref().unwrap().sheet.rows.len(), before);
    h.get_by_label("やり直す").click();
    step(&mut h);
    assert_eq!(app(&mut h).doc.as_ref().unwrap().sheet.rows.len(), before - 1);
}

#[test]
fn template_change_updates_the_check() {
    let mut h = harness();
    step(&mut h);
    app(&mut h).open_path(sample());
    step(&mut h);
    let before = app(&mut h).doc.as_ref().unwrap().people_with_issues();
    app(&mut h).adj.template.top_height = 330.0;
    step(&mut h);
    assert!(app(&mut h).doc.as_ref().unwrap().people_with_issues() > before);
}

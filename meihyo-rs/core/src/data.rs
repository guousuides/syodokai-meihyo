//! CSV の読み書きと、名票に描画する形への整形。
//! 整形は旧 Python 版の `preprocess_data` を移植したもの。
//!
//! 編集できるように、CSV はそのままの表（`Sheet`）として持ち、
//! 名票 1 枚分のデータ（`Entry`）は必要なときに行から作る。

use std::collections::HashMap;

use unicode_normalization::UnicodeNormalization;

use crate::font;
use crate::layout;

/// Google フォームの CSV で使う列。新規作成時やレビュー画面の並び順に使う。
pub const STANDARD_COLUMNS: [&str; 15] = [
    "タイムスタンプ",
    "氏名",
    "ふりがな",
    "学部",
    "学年",
    "作品形式",
    "作品名（臨書）",
    "釈文（臨書）",
    "コメント（臨書）",
    "作品名（創作）",
    "釈文（創作）",
    "コメント（創作）",
    "創作の種類",
    "作者名",
    "再提出",
];

/// 合作（団体で出品）の Google フォームで使う列。学部・学年の代わりに団体名がある。
pub const GROUP_COLUMNS: [&str; 14] = [
    "タイムスタンプ",
    "団体名",
    "氏名",
    "ふりがな",
    "作品形式",
    "作品名（臨書）",
    "釈文（臨書）",
    "コメント（臨書）",
    "作品名（創作）",
    "釈文（創作）",
    "コメント（創作）",
    "創作の種類",
    "作者名",
    "再提出",
];

/// CSV の表そのもの。
#[derive(Debug, Clone, Default, PartialEq)]
pub struct Sheet {
    pub headers: Vec<String>,
    pub rows: Vec<Vec<String>>,
    /// 合作として作るか（画面のトグルで切り替える。CSV には保存しない）
    pub group: bool,
}

impl Sheet {
    /// CSV のバイト列を読み込む。UTF-8（BOM 有無どちらも可）→ Shift_JIS の順に試す。
    pub fn parse(bytes: &[u8]) -> Result<Sheet, String> {
        let text = decode(bytes);
        let mut reader = csv::ReaderBuilder::new()
            .flexible(true)
            .from_reader(text.as_bytes());

        let headers: Vec<String> = reader
            .headers()
            .map_err(|e| format!("CSV のヘッダーを読めませんでした: {e}"))?
            .iter()
            .map(|h| h.trim().to_string())
            .collect();

        for required in ["氏名", "作品形式"] {
            if !headers.iter().any(|h| h == required) {
                return Err(format!(
                    "CSV に「{required}」列がありません。Google フォームから書き出した CSV か確認してください。"
                ));
            }
        }

        let mut rows = Vec::new();
        for (i, record) in reader.records().enumerate() {
            let record = record.map_err(|e| format!("{} 行目を読めませんでした: {e}", i + 2))?;
            let mut row: Vec<String> = record.iter().map(str::to_string).collect();
            row.resize(headers.len(), String::new());
            if row.iter().all(|c| c.trim().is_empty()) {
                continue; // 空行
            }
            rows.push(row);
        }
        Ok(Sheet { headers, rows, group: false })
    }

    /// UTF-8（BOM 付き・Excel でも文字化けしない）の CSV にする。
    pub fn to_csv(&self) -> Vec<u8> {
        let mut w = csv::Writer::from_writer(b"\xEF\xBB\xBF".to_vec());
        w.write_record(&self.headers).expect("メモリへの書き込みは失敗しない");
        for row in &self.rows {
            w.write_record(row).expect("メモリへの書き込みは失敗しない");
        }
        w.into_inner().expect("メモリへの書き込みは失敗しない")
    }

    pub fn column(&self, name: &str) -> Option<usize> {
        self.headers.iter().position(|h| h == name)
    }

    /// 列がなければ末尾に足して、その番号を返す。
    pub fn ensure_column(&mut self, name: &str) -> usize {
        if let Some(i) = self.column(name) {
            return i;
        }
        self.headers.push(name.to_string());
        for row in &mut self.rows {
            row.push(String::new());
        }
        self.headers.len() - 1
    }

    pub fn empty_row(&self) -> Vec<String> {
        vec![String::new(); self.headers.len()]
    }

    /// 合作として作っているか。
    pub fn is_group(&self) -> bool {
        self.group
    }

    /// 個人／合作を切り替える。使う列（学部・学年／団体名）がなければ足す。入力済みの内容は消さない。
    pub fn set_group(&mut self, group: bool) {
        self.group = group;
        if group {
            self.ensure_column("団体名");
        } else {
            self.ensure_column("学部");
            self.ensure_column("学年");
        }
    }

    pub fn entry(&self, row: usize) -> Entry {
        let map: HashMap<&str, &str> = self
            .headers
            .iter()
            .map(String::as_str)
            .zip(self.rows[row].iter().map(String::as_str))
            .collect();
        build_entry(&map, self.is_group())
    }

    pub fn entries(&self) -> Vec<Entry> {
        (0..self.rows.len()).map(|i| self.entry(i)).collect()
    }
}

/// 名票 1 枚分のデータ（整形済み）。
#[derive(Debug, Clone, Default)]
pub struct Entry {
    pub name: String,
    /// 「（ふりがな）」の形に整形済み。空なら空文字。
    pub furigana: String,
    pub department_year: String,
    pub work_type: String,
    /// 例: 「臨　王羲之　「蘭亭序」」
    pub work_info: String,
    /// 下段に横書きする法帖名。例: 「王羲之「蘭亭序」」
    pub work_info_exp: String,
    pub shakubun: String,
    pub comment: String,
    pub rinsho_kaisetsu: String,
    /// 「再提出」「２回以上」などをそのまま保持。
    pub resubmission: String,
    /// 合作か。
    pub group: bool,
    /// 作者名（チェック用）。
    pub writer: String,
    /// 作品名（チェック用）。
    pub work_name: String,
}

impl Entry {
    pub fn is_rinsho(&self) -> bool {
        self.work_type == "臨"
    }

    /// 個別出力時のファイル名。
    pub fn file_name(&self) -> String {
        let raw = format!("{} {}", self.name, self.work_info);
        let safe: String = raw
            .chars()
            .filter(|c| !matches!(c, '\\' | '/' | '*' | '?' | ':' | '"' | '<' | '>' | '|' | '\n' | '\r'))
            .collect();
        format!("{}.pdf", safe.trim())
    }
}

fn decode(bytes: &[u8]) -> String {
    let bytes = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
    match std::str::from_utf8(bytes) {
        Ok(s) => s.to_string(),
        Err(_) => encoding_rs::SHIFT_JIS.decode(bytes).0.into_owned(),
    }
}

/// 作品形式に応じて読む列名（例: 作品名（臨書） / 作品名（創作））。
pub fn work_column(base: &str, rinsho: bool) -> String {
    format!("{base}（{}）", if rinsho { "臨書" } else { "創作" })
}

fn build_entry(row: &HashMap<&str, &str>, group: bool) -> Entry {
    let get = |key: &str| row.get(key).map(|v| v.to_string()).unwrap_or_default();

    let work_type = get("作品形式");
    let rinsho = work_type == "臨";
    let pick = |base: &str| get(&work_column(base, rinsho));
    let work_name = pick("作品名");
    let writer = get("作者名");
    let creation_type = get("創作の種類");

    // 作品名がまだ空のとき（白紙から入力中など）は、かぎ括弧も出さない
    let title = if work_name.is_empty() { String::new() } else { format!("「{work_name}」") };

    let work_info_exp = if writer == "無し" {
        title.clone()
    } else if rinsho {
        format!("{writer}{title}")
    } else {
        String::new()
    };

    let parts: Vec<&str> = if writer.is_empty() {
        vec![&creation_type, &title]
    } else if writer == "無し" {
        vec![&work_type, &title]
    } else {
        vec![&work_type, &writer, &title]
    };
    let work_info = parts.into_iter().filter(|p| !p.is_empty()).collect::<Vec<_>>().join("　");

    // 合作は学部学年の欄に団体名を書く
    let department_year = if group {
        get("団体名")
    } else if row.contains_key("学部") && row.contains_key("学年") {
        format!("{} {}", get("学部"), get("学年"))
    } else {
        String::new()
    };

    // ふりがなは個人なら（）で囲む。合作は旧版と同じくそのまま
    let furigana = get("ふりがな").trim().to_string();
    let furigana = if furigana.is_empty() || group { furigana } else { format!("（{furigana}）") };

    Entry {
        name: get("氏名"),
        furigana,
        department_year,
        work_type,
        work_info,
        work_info_exp,
        shakubun: pick("釈文"),
        comment: pick("コメント"),
        rinsho_kaisetsu: to_full_width(&get("臨書解説")),
        resubmission: get("再提出"),
        writer,
        work_name,
        group,
    }
}

/// 半角英数記号・スペース・半角カナを全角にする。
pub fn to_full_width(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut kana = String::new();
    let flush = |kana: &mut String, out: &mut String| {
        if !kana.is_empty() {
            out.extend(kana.nfkc());
            kana.clear();
        }
    };
    for c in text.chars() {
        let code = c as u32;
        if (0xFF61..=0xFF9F).contains(&code) {
            kana.push(c);
            continue;
        }
        flush(&mut kana, &mut out);
        match code {
            0x20 => out.push('\u{3000}'),
            0x21..=0x7E => out.push(char::from_u32(code + 0xFEE0).unwrap()),
            _ => out.push(c),
        }
    }
    flush(&mut kana, &mut out);
    out
}

// ==========================================
// レビュー（入力内容のチェック）
// ==========================================

#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum Severity {
    /// 名票が正しく作れない・はみ出す
    Error,
    /// 念のため確認したほうがよい
    Warning,
}

#[derive(Debug, Clone)]
pub struct Issue {
    pub severity: Severity,
    /// 関係する列（CSV 上の列名）
    pub column: String,
    pub message: String,
}

/// 1 人分の入力をチェックする。
pub fn review(entry: &Entry) -> Vec<Issue> {
    let mut issues = Vec::new();
    let mut push = |severity, column: &str, message: String| {
        issues.push(Issue { severity, column: column.to_string(), message });
    };
    let rinsho = entry.is_rinsho();
    let col = |base: &str| work_column(base, rinsho);

    if entry.name.trim().is_empty() {
        push(Severity::Error, "氏名", "氏名が空です。".into());
    }
    if entry.work_type.trim().is_empty() {
        push(Severity::Error, "作品形式", "作品形式が空です（「臨」または「創作」）。".into());
    }
    if rinsho && entry.writer.trim().is_empty() {
        push(Severity::Warning, "作者名", "臨書なのに作者名が空です。作者がいない場合は「無し」と入れてください。".into());
    }
    if entry.work_name.trim().is_empty() {
        push(Severity::Error, &col("作品名"), "作品名が空です。".into());
    }

    let furi = entry.furigana.trim_start_matches('（').trim_end_matches('）');
    if furi.is_empty() {
        push(Severity::Warning, "ふりがな", "ふりがなが空です。".into());
    } else if let Some(c) = furi.chars().find(|c| !is_hiragana_like(*c)) {
        push(Severity::Warning, "ふりがな", format!("ふりがなにひらがな以外の文字「{c}」があります。"));
    }

    // はみ出しチェック
    let len = |s: &str| s.chars().count() as f32;
    if len(&entry.department_year) * layout::BIG_SIZE > layout::DEPARTMENT_YEAR_SPACE {
        if entry.group {
            push(Severity::Error, "団体名", "団体名が長すぎて枠からはみ出します。".into());
        } else {
            push(Severity::Error, "学部", "学部学年が長すぎて枠からはみ出します。".into());
        }
    }
    let name_height = len(&entry.name) * layout::BIG_SIZE + len(&entry.furigana) * layout::FURIGANA_SIZE;
    if name_height > layout::NAME_SPACE {
        push(Severity::Error, "氏名", "氏名とふりがなが長すぎて枠からはみ出します。".into());
    }
    if len(&entry.work_info) * layout::BIG_SIZE > layout::WORK_INFO_SPACE {
        push(Severity::Error, &col("作品名"), "作品情報（作者名・作品名）が長すぎて枠からはみ出します。".into());
    }
    let lines = layout::wrap_count(&entry.shakubun, layout::BODY_MAX_CHARS) + 1;
    if lines > layout::SHAKUBUN_MAX_LINES {
        push(Severity::Error, &col("釈文"), format!("釈文が {lines} 行になり、枠（{} 行）からはみ出します。", layout::SHAKUBUN_MAX_LINES));
    }
    let lines = layout::wrap_count(&entry.comment, layout::BODY_MAX_CHARS) + 1;
    if lines > layout::COMMENT_MAX_LINES {
        push(Severity::Error, &col("コメント"), format!("コメントが {lines} 行になり、枠（{} 行）からはみ出します。", layout::COMMENT_MAX_LINES));
    }

    // フォントにない文字（PDF で表示されない）
    let fields = [
        ("氏名", &entry.name),
        ("ふりがな", &entry.furigana),
        (&*col("作品名"), &entry.work_info),
        (&*col("釈文"), &entry.shakubun),
        (&*col("コメント"), &entry.comment),
    ];
    for (column, text) in fields {
        let missing: String = text.chars().filter(|c| !c.is_whitespace() && !font::has_glyph(*c)).collect();
        if !missing.is_empty() {
            push(Severity::Error, column, format!("フォントにない文字があり、PDF で表示されません：{missing}（「フォント」画面で対応フォントを追加できます）"));
        }
    }

    issues.sort_by_key(|i| i.severity);
    issues
}

fn is_hiragana_like(c: char) -> bool {
    matches!(c, 'ぁ'..='ゖ' | 'ー' | '・' | '　' | ' ' | 'ゝ' | 'ゞ')
}

#[cfg(test)]
mod tests {
    use super::*;

    const CSV: &str = "氏名,ふりがな,学部,学年,作品形式,作品名（臨書）,釈文（臨書）,コメント（臨書）,作者名\n\
                       佐久間信之,さくまのぶゆき,法学部,3年,臨,蘭亭序,\"永和九年\n二行目\",楽しかった,王羲之\n";

    #[test]
    fn full_width() {
        assert_eq!(to_full_width("Ab 1ｶﾞ"), "Ａｂ\u{3000}１ガ");
    }

    #[test]
    fn rinsho_row() {
        let e = Sheet::parse(CSV.as_bytes()).unwrap().entry(0);
        assert_eq!(e.furigana, "（さくまのぶゆき）");
        assert_eq!(e.department_year, "法学部 3年");
        assert_eq!(e.work_info, "臨　王羲之　「蘭亭序」");
        assert_eq!(e.work_info_exp, "王羲之「蘭亭序」");
        assert_eq!(e.file_name(), "佐久間信之 臨　王羲之　「蘭亭序」.pdf");
        assert!(review(&e).is_empty(), "{:?}", review(&e));
    }

    #[test]
    fn group_row() {
        let csv = "団体名,氏名,ふりがな,作品形式,作品名（創作）,創作の種類
書道部有志,山田花子,やまだはなこ,創作,春,自由作品
";
        let mut sheet = Sheet::parse(csv.as_bytes()).unwrap();
        assert!(!sheet.is_group()); // 自動では切り替えない
        sheet.set_group(true);
        let e = sheet.entry(0);
        assert_eq!(e.department_year, "書道部有志");
        assert_eq!(e.furigana, "やまだはなこ"); // 合作は（）を付けない
    }

    #[test]
    fn csv_roundtrip() {
        let sheet = Sheet::parse(CSV.as_bytes()).unwrap();
        assert_eq!(Sheet::parse(&sheet.to_csv()).unwrap(), sheet);
    }

    #[test]
    fn review_finds_problems() {
        let mut sheet = Sheet::parse(CSV.as_bytes()).unwrap();
        let furi = sheet.column("ふりがな").unwrap();
        sheet.rows[0][furi] = "サクマ".into();
        let comment = sheet.column("コメント（臨書）").unwrap();
        sheet.rows[0][comment] = "あ".repeat(400);
        let issues = review(&sheet.entry(0));
        assert!(issues.iter().any(|i| i.column == "ふりがな"));
        assert!(issues.iter().any(|i| i.column == "コメント（臨書）" && i.severity == Severity::Error));
    }
}

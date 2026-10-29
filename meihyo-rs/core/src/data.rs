//! CSV の読み込みと、名票に描画する形への整形。
//! 旧 Python 版の `preprocess_data` を移植したもの。

use std::collections::HashMap;

use unicode_normalization::UnicodeNormalization;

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
            .filter(|c| !matches!(c, '\\' | '/' | '*' | '?' | ':' | '"' | '<' | '>' | '|'))
            .collect();
        format!("{}.pdf", safe.trim())
    }
}

/// CSV のバイト列を読み込む。UTF-8（BOM 有無どちらも可）→ Shift_JIS の順に試す。
pub fn parse_csv(bytes: &[u8]) -> Result<Vec<Entry>, String> {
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

    let mut entries = Vec::new();
    for (i, record) in reader.records().enumerate() {
        let record = record.map_err(|e| format!("{} 行目を読めませんでした: {e}", i + 2))?;
        let row: HashMap<&str, &str> = headers
            .iter()
            .map(String::as_str)
            .zip(record.iter())
            .collect();
        let entry = build_entry(&row);
        if entry.name.is_empty() && entry.work_info_exp.is_empty() && entry.shakubun.is_empty() {
            continue; // 空行
        }
        entries.push(entry);
    }
    Ok(entries)
}

fn decode(bytes: &[u8]) -> String {
    let bytes = bytes.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(bytes);
    match std::str::from_utf8(bytes) {
        Ok(s) => s.to_string(),
        Err(_) => encoding_rs::SHIFT_JIS.decode(bytes).0.into_owned(),
    }
}

fn build_entry(row: &HashMap<&str, &str>) -> Entry {
    let get = |key: &str| row.get(key).map(|v| v.to_string()).unwrap_or_default();

    let work_type = get("作品形式");
    let rinsho = work_type == "臨";
    let pick = |base: &str| get(&format!("{base}（{}）", if rinsho { "臨書" } else { "創作" }));
    let work_name = pick("作品名");
    let writer = get("作者名");
    let creation_type = get("創作の種類");

    let work_info_exp = if writer == "無し" {
        format!("「{work_name}」")
    } else if rinsho {
        format!("{writer}「{work_name}」")
    } else {
        String::new()
    };

    let work_info = if writer.is_empty() {
        format!("{creation_type}　「{work_name}」")
    } else if writer == "無し" {
        format!("{work_type}　「{work_name}」")
    } else {
        format!("{work_type}　{writer}　「{work_name}」")
    };

    let department_year = if row.contains_key("学部") && row.contains_key("学年") {
        format!("{} {}", get("学部"), get("学年"))
    } else {
        String::new()
    };

    let furigana = get("ふりがな").trim().to_string();
    let furigana = if furigana.is_empty() { furigana } else { format!("（{furigana}）") };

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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn full_width() {
        assert_eq!(to_full_width("Ab 1ｶﾞ"), "Ａｂ\u{3000}１ガ");
    }

    #[test]
    fn rinsho_row() {
        let csv = "氏名,ふりがな,学部,学年,作品形式,作品名（臨書）,釈文（臨書）,コメント（臨書）,作者名\n\
                   佐久間信之,さくまのぶゆき,法学部,3年,臨,蘭亭序,永和九年,楽しかった,王羲之\n";
        let e = &parse_csv(csv.as_bytes()).unwrap()[0];
        assert_eq!(e.furigana, "（さくまのぶゆき）");
        assert_eq!(e.department_year, "法学部 3年");
        assert_eq!(e.work_info, "臨　王羲之　「蘭亭序」");
        assert_eq!(e.work_info_exp, "王羲之「蘭亭序」");
        assert_eq!(e.file_name(), "佐久間信之 臨　王羲之　「蘭亭序」.pdf");
    }
}

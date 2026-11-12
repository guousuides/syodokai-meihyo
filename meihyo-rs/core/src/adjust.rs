//! 文字ごとの位置調整。
//!
//! 縦書きは 1 文字ずつ置いているため、句読点・括弧・英字などは位置をずらしたり
//! 90° 回したりする必要がある。その量を欄ごとの表として持つ。
//! 既定値は旧 Python 版の値。アプリの「文字調整」画面で変更し、JSON で保存する。

use std::collections::BTreeMap;

use serde::{Deserialize, Serialize};

/// 調整表を持つ欄。
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Serialize, Deserialize, Hash)]
pub enum Field {
    /// 学部学年
    DepartmentYear,
    /// 氏名・ふりがな
    Name,
    /// 作品情報（臨　王羲之　「蘭亭序」）
    WorkInfo,
    /// 釈文・コメント
    Body,
    /// 釈文・コメントで行末にぶら下げた句読点
    Hanging,
    /// 新入生の名票（個人情報・作品名・コメント。旧 newbie.py の値）
    Freshman,
    /// 法帖コピーの学部学年・名前（旧 copybook_app.py の値）
    CopybookName,
    /// 法帖コピーの作品情報（臨　「蘭亭序」　王羲之）
    CopybookInfo,
    /// 法帖コピーの釈文
    CopybookBody,
}

impl Field {
    pub const ALL: [Field; 9] = [
        Field::DepartmentYear,
        Field::Name,
        Field::WorkInfo,
        Field::Body,
        Field::Hanging,
        Field::Freshman,
        Field::CopybookName,
        Field::CopybookInfo,
        Field::CopybookBody,
    ];

    pub fn label(self) -> &'static str {
        match self {
            Field::DepartmentYear => "学部学年",
            Field::Name => "氏名・ふりがな",
            Field::WorkInfo => "作品情報",
            Field::Body => "釈文・コメント",
            Field::Hanging => "行末のぶら下げ",
            Field::Freshman => "新入生の名票",
            Field::CopybookName => "法帖コピーの名前",
            Field::CopybookInfo => "法帖コピーの作品情報",
            Field::CopybookBody => "法帖コピーの釈文",
        }
    }
}

/// 1 文字分の調整（単位 pt。x は右、y は上が正）。
#[derive(Debug, Clone, Copy, PartialEq, Default, Serialize, Deserialize)]
pub struct Adj {
    pub x: f32,
    pub y: f32,
    /// 回転角度（反時計回り・度）。None なら「回転する文字」の設定に従う。
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub angle: Option<f32>,
}

/// 線の見た目。`gray` は 0（黒）〜 1（白）、`dash` は線と間隔の長さ（pt）。
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
pub struct LineStyle {
    pub width: f32,
    pub gray: f32,
    pub dash: (f32, f32),
}

/// 名票のテンプレート（枠の大きさ・線の見た目・切り取り線の位置）。単位 pt。既定値は旧版の値。
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(default)]
pub struct Template {
    /// 個人・合作の枠の幅
    pub card_width: f32,
    /// 個人・合作の上段の枠の高さ
    pub top_height: f32,
    /// 個人・合作の下段の枠の高さ
    pub bottom_height: f32,
    /// 新入生の枠の幅
    pub freshman_width: f32,
    /// 新入生の枠の高さ
    pub freshman_height: f32,
    /// 枠線（`dash` は使わない）
    pub frame: LineStyle,
    /// 縦の切り取り線（人と人の間）
    pub cut: LineStyle,
    /// 縦の切り取り線を既定の位置から右へずらす量
    pub cut_offset: f32,
    /// 創作の名票の横の切り取り線
    pub work_cut: LineStyle,
    /// 横の切り取り線を既定の位置から上へずらす量
    pub work_cut_offset: f32,
}

impl Default for Template {
    fn default() -> Self {
        Template {
            card_width: 260.0,
            top_height: 580.0,
            bottom_height: 190.0,
            freshman_width: 235.32,
            freshman_height: 511.5,
            frame: LineStyle { width: 1.0, gray: 0.0, dash: (0.0, 0.0) },
            cut: LineStyle { width: 0.5, gray: 0.5, dash: (2.0, 4.0) },
            cut_offset: 0.0,
            work_cut: LineStyle { width: 0.3, gray: 0.0, dash: (1.0, 5.0) },
            work_cut_offset: 0.0,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct Adjustments {
    /// 縦書き時に 90° 回して描く文字（全欄共通）。
    pub rotated: String,
    pub tables: BTreeMap<Field, BTreeMap<char, Adj>>,
    /// 以前の設定ファイルにはないので、なければ既定値
    #[serde(default)]
    pub template: Template,
    /// 名前を付けて残したテンプレート
    #[serde(default)]
    pub presets: BTreeMap<String, Template>,
}

impl Adjustments {
    pub fn get(&self, field: Field, ch: char) -> Adj {
        self.tables.get(&field).and_then(|t| t.get(&ch)).copied().unwrap_or_default()
    }

    /// 実際に使う回転角度。
    pub fn angle(&self, adj: &Adj, ch: char) -> Option<f32> {
        adj.angle.or_else(|| self.rotated.contains(ch).then_some(270.0))
    }

    pub fn table_mut(&mut self, field: Field) -> &mut BTreeMap<char, Adj> {
        self.tables.entry(field).or_default()
    }

    pub fn to_json(&self) -> String {
        serde_json::to_string_pretty(self).expect("調整値は常に JSON にできる")
    }

    pub fn from_json(s: &str) -> Result<Self, String> {
        let mut adj: Adjustments = serde_json::from_str(s).map_err(|e| format!("調整ファイルを読めませんでした: {e}"))?;
        // 後から増えた欄（新入生など）は既定値で補う
        let defaults = Adjustments::default();
        for (field, table) in defaults.tables {
            adj.tables.entry(field).or_insert(table);
        }
        Ok(adj)
    }
}

const SMALL_KANA: &str = "っゃゅょぁぃぅぇ";
const LATIN: &str = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ";
const FW_LATIN: &str = "ａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺ";

fn table(pairs: &[(&str, f32, f32)]) -> BTreeMap<char, Adj> {
    let mut t = BTreeMap::new();
    for &(chars, x, y) in pairs {
        for c in chars.chars() {
            t.insert(c, Adj { x, y, angle: None });
        }
    }
    t
}

impl Default for Adjustments {
    fn default() -> Self {
        let hanging = table(&[
            ("。、", 8.0, -2.0),
            ("」", 3.0, -5.0),
            ("』)", 2.0, -5.0),
            ("）]}", 4.0, 0.0),
        ]);
        let body = table(&[
            ("。、，", 7.0, 5.0),
            (SMALL_KANA, 1.0, 0.0),
            ("ぉ", 1.0, 0.0),
            ("ー～", 4.0, 8.0),
            ("(", 4.5, 10.0),
            (")", 4.5, 3.0),
            ("（", 4.0, 12.5),
            ("）", 4.0, 7.5),
            ("[]{}『』", 3.0, -5.0),
            ("「", 5.0, 12.0),
            ("」", 3.0, 4.0),
            ("→←↑↓", 11.5, 8.0),
            (LATIN, 4.0, 7.0),
            ("0123456789!", 2.5, 0.0),
            (FW_LATIN, 3.5, 9.0),
            (":-", 5.0, 2.0),
        ]);
        let mut work_info = table(&[
            ("。、", 5.0, 3.0),
            (SMALL_KANA, 1.0, 0.0),
            ("ぉ", 0.5, 0.0),
            ("ー", 7.0, 15.0),
            ("(", 9.5, 8.0),
            (")", 9.5, 2.0),
            ("（", 9.5, 10.0),
            ("）", 9.5, 6.0),
            ("[]{}", 2.0, -3.0),
            ("『", 8.0, 15.0),
            ("』", 5.0, 14.0),
            ("-", 10.0, 4.0),
            ("→←↑↓", 9.5, 6.0),
            (LATIN, 5.0, 11.0),
            ("〈〉～", 7.5, 15.0),
            ("!", 6.0, 15.0),
            ("，", 12.0, 5.0),
        ]);
        work_info.insert('「', Adj { x: 10.0, y: 14.0, angle: Some(270.0) });
        work_info.insert('」', Adj { x: 6.0, y: 15.0, angle: Some(270.0) });
        let name = table(&[
            ("。、", 4.0, 2.0),
            (SMALL_KANA, 1.0, 1.0),
            ("ぉ", 1.0, 1.0),
            ("ー", 8.0, 5.0),
            ("(", 8.5, 7.0),
            (")", 8.5, 1.0),
            ("（", 5.5, 10.0),
            ("）", 5.0, 11.0),
        ]);
        let department_year = table(&[
            ("。、", 6.0, 4.0),
            ("0123456789", 1.5, 0.0),
            ("ー", 7.0, 17.0),
        ]);
        // 新入生の名票（旧 newbie.py の PUNCTUATION_ADJUSTMENTS）
        let freshman = table(&[
            ("。、", 7.0, 5.0),
            (SMALL_KANA, 1.0, 3.0),
            ("ぉ", 1.0, 3.0),
            ("ー", 5.0, 12.0),
            ("(", 4.5, 10.0),
            (")", 4.5, 3.0),
            ("（", 4.0, 10.0),
            ("）", 4.0, 8.0),
            ("「", 6.0, 12.0),
            ("」", 3.0, 7.0),
            ("『』", 3.0, -5.0),
            ("0123456789", 2.5, 0.0),
        ]);
        // 法帖コピー（旧 copybook_app.py。26pt）。欄の表になければ共通の表（PUNCTUATION_ADJUSTMENTS）を使っていたので、共通の表に重ねる
        let cb_body = table(&[
            ("。", 15.0, 13.0),
            ("、，", 7.0, 5.0),
            (SMALL_KANA, 1.0, 0.0),
            ("ぉ", 1.0, 0.0),
            ("ー", 4.0, 8.0),
            ("(", 4.5, 10.0),
            (")", 4.5, 3.0),
            ("（", 4.0, 12.5),
            ("）", 4.0, 7.5),
            ("[]{}『』", 3.0, -5.0),
            ("「", 5.0, 12.0),
            ("」", 3.0, 4.0),
            ("-", 12.0, 6.0),
            ("→←↑↓", 11.5, 8.0),
        ]);
        let mut cb_name = cb_body.clone();
        cb_name.extend(table(&[("0123456789", 1.5, 0.0), ("ー", 10.0, 20.0)]));
        let mut cb_info = cb_body.clone();
        cb_info.extend(table(&[
            ("。、", 5.0, 3.0),
            (SMALL_KANA, 1.0, 0.0),
            ("ぉ", 0.5, 0.0),
            ("ー", 7.0, 15.0),
            ("(", 9.5, 8.0),
            (")", 9.5, 2.0),
            ("（", 9.5, 10.0),
            ("）", 9.5, 6.0),
            ("[]{}『』", 2.0, -3.0),
            ("-", 10.0, 4.0),
            ("→←↑↓", 9.5, 6.0),
            ("〈〉～", 7.5, 15.0),
            ("!", 6.0, 15.0),
            ("，", 12.0, 5.0),
        ]));
        cb_info.insert('「', Adj { x: 10.0, y: 25.0, angle: Some(270.0) });
        cb_info.insert('」', Adj { x: 6.0, y: 18.0, angle: Some(270.0) });
        let rotated = format!("()（）[]{{}}「」『』ー-→←↑↓＜＞〈〉～!:{LATIN}{FW_LATIN}");
        Adjustments {
            template: Template::default(),
            presets: BTreeMap::new(),
            rotated,
            tables: BTreeMap::from([
                (Field::DepartmentYear, department_year),
                (Field::Name, name),
                (Field::WorkInfo, work_info),
                (Field::Body, body),
                (Field::Hanging, hanging),
                (Field::Freshman, freshman),
                (Field::CopybookName, cb_name),
                (Field::CopybookInfo, cb_info),
                (Field::CopybookBody, cb_body),
            ]),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn json_roundtrip() {
        let a = Adjustments::default();
        assert_eq!(Adjustments::from_json(&a.to_json()).unwrap(), a);
    }
}

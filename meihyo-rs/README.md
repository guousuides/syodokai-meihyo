# 名票作成（Rust 版）

Google フォームの CSV から書道展の名票 PDF を作るアプリです。旧 Python 版（`../meihyo.py`）を Rust + Tauri で作り直しました。
Windows / macOS のデスクトップアプリとして動き、同じコードで iPhone / iPad 版もビルドできます。

## 使い方

1. **CSV を読み込む** … 「CSV ファイルを選ぶ」から Google フォームの CSV を選ぶ（UTF-8 / Shift_JIS どちらでも可）
2. **内容を確認する** … 読み込んだ人の一覧が出ます。名前を押すとその人の名票がプレビューされます。
   「臨書 / 創作」「再提出」はタグで表示されます。
3. **PDF を作る**
   - **まとめて 1 つの PDF** … A4 1 枚に 2 人ずつ（印刷用）
   - **1 人ずつ別の PDF** … 選んだフォルダの中に `nameplate` フォルダを作って人数分保存

iOS では保存先を選ぶダイアログがないため、アプリの「書類」フォルダに保存します。
「ファイル」アプリの **このiPhone内 → 名票作成** から開けます。

CSV の列の仕様は旧版と同じです（`../README.md` の「4. 入力データの仕様」を参照）。

## フォントについて（OS による差をなくす仕組み）

旧版は Windows の `HGRGE.TTC` / `msmincho.ttc` に頼っていたため、Windows 以外では動きませんでした。
新版は **IPAex明朝**（`fonts/ipaexm.ttf`）をアプリ本体に埋め込み、

- PDF に埋め込む文字（使った字だけをサブセット化するので PDF は数十 KB）
- 画面の文字・プレビュー

のすべてで同じフォントファイルを使います。そのため、OS にどのフォントが入っているかに関係なく、どの環境でも同じ見た目になります。

フォントを変えたい場合は `fonts/ipaexm.ttf` を差し替えて `core/src/font.rs` のファイル名を直してください（TrueType 形式の `.ttf` を推奨）。
IPAex フォントは IPA フォントライセンス v1.0 の下で再配布しています（`fonts/IPA_Font_License_Agreement_v1.0.txt`）。

## 構成

```
meihyo-rs/
├── core/            名票の中身（UI に依存しない）
│   └── src/
│       ├── data.rs    CSV 読み込み・整形（旧 preprocess_data）
│       ├── layout.rs  配置・文字ごとの位置調整・禁則処理  ← 見た目の調整はここ
│       ├── pdf.rs     PDF 書き出し
│       ├── svg.rs     プレビュー用 SVG 書き出し
│       └── font.rs    同梱フォント
├── src-tauri/       アプリ本体（ファイル保存などの処理）
├── ui/              画面（HTML / CSS / JS）
└── fonts/           同梱フォント
```

PDF とプレビューは `layout.rs` が作る同じ描画命令から出力しているので、プレビューで見えた通りの PDF になります。

### よくある調整

- **配置を動かしたい** … `core/src/layout.rs` の `draw_card` の座標（旧版の `COORDINATES` に相当）
- **特定の文字の位置がずれる** … 同ファイルの `tables()` 内の各表（旧版の `*_ADJUSTMENTS`）
- **太さを変えたい** … `BOLD_WIDTH_RATIO`

## 開発

必要なもの: Rust（stable）、Node.js

```sh
npm install
npm run dev      # 開発用に起動
npm run build    # インストーラーを作成（target/release/bundle/ 以下）
cargo test -p meihyo-core   # 整形・折り返しのテスト
```

Windows で Visual Studio Build Tools が無い場合は、MinGW を使う `x86_64-pc-windows-gnu` ツールチェーンでもビルドできます。

### iOS 版

Mac（Xcode 入り）が必要です。

```sh
rustup target add aarch64-apple-ios aarch64-apple-ios-sim
npm run ios:init   # src-tauri/gen/apple を生成（初回のみ）
npm run ios:dev    # シミュレーター / 実機で起動
npm run ios:build  # 配布用ビルド
```

`src-tauri/Info.ios.plist` で「ファイル」アプリへの公開（`UIFileSharingEnabled`）を有効にしています。

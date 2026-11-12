# 名票作成（Rust 版）

Google フォームの CSV から書道展の名票 PDF を作るアプリです。旧 Python 版（`../meihyo.py`）を作り直したもので、
画面も含めてすべて Rust（[egui](https://github.com/emilk/egui)）で書いています。
Windows と Mac の両方で動きます。フォントを同梱しているので、どちらでも同じ見た目になります。

## インストール（使う人向け）

**Windows**：PowerShell に次の 1 行を貼り付けて実行します。デスクトップとスタートメニューに「名票作成」ができます。

```powershell
irm https://raw.githubusercontent.com/guousuides/syodokai-meihyo/main/meihyo-rs/dist/install.ps1 | iex
```

もう一度実行すると最新版に更新されます。アンインストールは次のとおりです。

```powershell
& ([scriptblock]::Create((irm https://raw.githubusercontent.com/guousuides/syodokai-meihyo/main/meihyo-rs/dist/install.ps1))) -Uninstall
```

コマンドを使わない場合は、[リリース](https://github.com/guousuides/syodokai-meihyo/releases/latest) から
`meihyo-windows.zip` をダウンロードして展開し、`meihyo.exe` をダブルクリックしても使えます。

**Mac**：ターミナルに次の 1 行を貼り付けて実行します。この Mac でビルドするので、初回は 5〜10 分ほどかかります。

```sh
curl -fsSL https://raw.githubusercontent.com/guousuides/syodokai-meihyo/main/meihyo-rs/dist/install.sh | sh
```

インストール後はターミナルで `meihyo` と入力すると起動します。

### 配布する人向け（新しい版を出すとき）

```powershell
powershell -ExecutionPolicy Bypass -File dist\package.ps1
```

`dist\out\meihyo-windows.zip`（exe・ライセンス・使い方・サンプル CSV 入り）ができます。
これを GitHub のリリースに `meihyo-windows.zip` という名前で添付すると、上のインストールコマンドがその版を入れるようになります。

## 起動（開発中）

**Windows**

```
target\release\meihyo.exe
```

ダブルクリックで起動します。CSV を exe にドラッグ＆ドロップしても開けます。

**Mac**

Mac では、その Mac でビルドしてから使います（下の「Mac でのビルド」を参照）。

```sh
./target/release/meihyo
```

ターミナルから起動します。`./target/release/meihyo 名票.csv` のように CSV を渡すと、開いた状態で起動します。

## 作成モード（名票の種類）

左のメニューのいちばん上で切り替えます。CSV を開くときも、このモードで読み込みます（自動では判定しません）。

| モード | 名票 | CSV の主な列 | 元にしたツール |
| --- | --- | --- | --- |
| **個人** | A4 縦に 2 人。学部学年・氏名（ふりがな）・作品情報・釈文・コメント | 学部, 学年, 氏名, ふりがな, 作品形式, … | `meihyo.py` |
| **合作** | 個人と同じ形で、学部学年の代わりに団体名。ふりがなに（）を付けない | 団体名, 氏名, ふりがな, 作品形式, … | `galtusaku.py` |
| **新入生** | A4 横に 3 人。個人情報（学部学年　名前（ふりがな））・作品名・コメント | タイムスタンプ, メールアドレス, Line名を教えてください！, 再提出, 学年, 学部, 名前, ふりがな, 作品名, コメント（以前の「姓」「名」の形式も読めます） | [meihyo-for-freshman-generator](https://github.com/guousuides/meihyo-for-freshman-generator) の `newbie.py` |
| **法帖コピー** | A4 縦に 1 人。法帖の写真・作品情報（臨　「法帖名」　作者）・釈文・学部学年名前 | タイムスタンプ, 姓, 名, 学部, 学年, 作品名, 作者, 釈文, 写真アップロード, 写真 | [copybook-generator](https://github.com/guousuides/copybook-generator) の `copybook_app.py` |

**法帖コピーの写真**：Google フォームでアップロードされた写真をまとめてダウンロード・展開し、そのフォルダ（またはその中の `img` フォルダ）に回答の CSV を置いて開きます。
「写真」列の名前と同じファイル、なければ名前の一部が一致する画像（jpg・png・gif・bmp・webp）を使います。見つからない人はレビューで知らせ、名票には点線の枠を出します。
釈文は 31 字以上なら半分で 2 行に分けます（自分で改行を入れた場合はそのまま）。見本は `samples/copybook/` にあります。

## 画面

左のメニューで切り替えます。

| 画面 | できること |
| --- | --- |
| **一覧・PDF 出力** | 出品者の一覧と名票のプレビュー。PDF を「まとめて 1 つ」または「1 人ずつ」作る |
| **PDF 全体の確認** | 「まとめて 1 つの PDF」で出力される全ページ（A4 に 2 人ずつ・新入生は 3 人ずつ・法帖コピーは 1 人ずつ）を並べて確認。押すとそのページを全画面で拡大 |
| **レビュー** | 1 人ずつ、入力内容・チェック結果・名票を並べて確認し、その場で直す（← → で前後へ） |
| **表で編集** | 表計算ソフトのように CSV を直接編集。行の追加・複製・削除 |
| **文字の位置調整** | 縦書きでずれる文字（句読点・括弧・英数字など）を、ドラッグで動かして調整 |
| **テンプレート** | 枠の大きさ、線の太さ・色の薄さ、切り取り線の位置・点線の間隔を変更。値は自動で保存され、PDF にも反映 |
| **フォント** | IPAex明朝にない字（人名の異体字など）を表示するためのフォントを追加 |

- 上部の **保存**（Ctrl+S、Mac は ⌘S）で CSV に書き戻します（UTF-8・BOM 付き。Excel でも文字化けしません）。**名前を付けて保存** は Ctrl+Shift+S です。
- プレビューは **ホイールで拡大縮小・ドラッグで移動・ダブルクリックで全体表示**。**全画面** ボタンで画面いっぱいに表示し、
  「印刷イメージ（A4・2 人）」に切り替えると印刷される 1 ページそのままを確認できます。
- プレビューの文字を押すと、その文字の位置調整画面に移ります。
- **元に戻す**（Ctrl+Z）・**やり直す**（Ctrl+Y）は、入力も行の追加・削除も 100 回分まで戻せます。
- CSV の列が作成モードと合わないときは、切り替えるか確認します（勝手には切り替えません）。
- 一覧は検索と並べ替えができます（画面の並びだけで、PDF の順番は CSV のままです）。
- 「印刷する」は PDF を PC の既定のアプリで開きます。印刷はそのアプリから行います。
- 名前の空白：新入生は詰めます。個人・合作は前後を除き、間の半角空白を全角にします。
- テンプレートは名前を付けて保存でき、はみ出しのチェックも枠の大きさに合わせて変わります。

### レビューで見つけること

- 氏名・作品形式・作品名が空
- ふりがなにひらがな以外の文字がある
- 臨書なのに作者名が空
- 学部学年・氏名・作品情報・釈文・コメントが枠からはみ出す
- どのフォントにもない字（そのままでは PDF で空白になる）

### 文字の位置調整

縦書きは 1 文字ずつ置いているため、句読点や括弧などは文字ごとに位置をずらしたり 90° 回したりしています（旧版の
`*_ADJUSTMENTS` の表）。この画面ではその値を、見本の文または実際の名票の上で文字をドラッグして決められます。

- 欄（学部学年・氏名・作品情報・釈文/コメント・行末のぶら下げ）ごとに値を持ちます
- 矢印キーで 0.5pt、Shift+矢印で 0.1pt ずつ動きます。うすい灰色は調整前の位置です
- 値は自動で保存され、PDF にもそのまま使われます。「書き出す／読み込む」で別の PC に持っていけます

### フォント

基本は同梱の **IPAex明朝**。IPAex にない字は、追加したフォントを上から順に探して描きます（PDF・画面とも同じ順）。

- 「この PC から対応フォントを探す」で、足りない字を含むフォントを PC 内から探して、おすすめ順に並べます
- 見つからなければ、人名の異体字に強い **IPAmj明朝**（無料）などを入手して「フォントファイルを追加」してください
- 使えるのは TrueType 形式（`.ttf`・`.ttc`）です。CFF 形式の `.otf` は PDF に埋め込めません
- 追加したフォントは設定フォルダにコピーして使うので、元のファイルを消しても大丈夫です

## 設定の保存場所

文字調整（`adjustments.json`）と追加フォント（`fonts/`）は次の場所に保存します。

- Windows：`%APPDATA%\syodokai\meihyo\config\`
- Mac：`~/Library/Application Support/jp.syodokai.meihyo/`

「フォント」画面の「この PC から対応フォントを探す」は、Windows では `C:\Windows\Fonts` など、
Mac では `/System/Library/Fonts`・`/Library/Fonts`・`~/Library/Fonts` を探します。

## 構成

```
meihyo-rs/
├── core/            名票の中身（画面に依存しない）
│   └── src/
│       ├── data.rs    CSV の読み書き・整形・入力チェック
│       ├── adjust.rs  文字ごとの位置調整（既定値は旧版の値）
│       ├── layout.rs  枠と各欄の配置・禁則処理      ← 枠や欄の位置を変えるときはここ
│       ├── pdf.rs     PDF 書き出し
│       └── font.rs    同梱フォントと追加フォント
├── app/             アプリ（egui）
│   └── src/
│       ├── app.rs     全体の枠組み・ファイル操作
│       ├── render.rs  名票の画面描画（PDF と同じ描画命令を描く）・拡大プレビュー
│       ├── fonts.rs   追加フォントの保存・PC 内のフォント探し
│       └── views/     各画面
├── fonts/           同梱フォント（名票用の IPAex明朝・画面用の IPAexゴシック、IPA フォントライセンス v1.0）
└── samples/         動作確認用の CSV（架空の 44 名。うち 4 名は要確認の例）。copybook/ は法帖コピーの見本（CSV と写真）
```

画面のプレビューと PDF は、`layout.rs` が作る同じ描画命令から描いているので、見たとおりの PDF になります。
画面の文字も同梱フォントで描くため、OS による見た目の差はありません。

## 開発

```sh
cargo run -p meihyo                 # 起動（開発用）
cargo build --release -p meihyo     # target/release/meihyo.exe を作る
cargo test -p meihyo-core           # 整形・折り返し・チェックのテスト
```

Windows で Visual Studio Build Tools が無い場合は、MinGW を使う `x86_64-pc-windows-gnu` ツールチェーンでビルドできます。

### Mac でのビルド

Mac では Mac 上でビルドします（Windows から Mac 用の実行ファイルは作れません）。

1. Xcode のコマンドラインツールを入れる：`xcode-select --install`
2. Rust を入れる：<https://rustup.rs> の手順どおり
3. このフォルダでビルドする：

```sh
cargo build --release -p meihyo
```

`target/release/meihyo` ができます。Apple シリコン（M1 以降）と Intel のどちらでも、その Mac 用にビルドされます。

※ Mac でのビルド・動作はまだ確認していません。うまくいかない場合はエラー内容を教えてください。

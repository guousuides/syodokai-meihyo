#!/bin/sh
# 名票作成アプリ（Mac）のインストール
#
# 使い方（ターミナルに貼り付けて実行）:
#   curl -fsSL https://raw.githubusercontent.com/guousuides/syodokai-meihyo/main/meihyo-rs/dist/install.sh | sh
#
# Mac 用の実行ファイルは配布していないので、この Mac でソースからビルドします（初回は 5〜10 分ほど）。
set -e

REPO="https://github.com/guousuides/syodokai-meihyo"

# Xcode のコマンドラインツール（ビルドに必要）
if ! xcode-select -p >/dev/null 2>&1; then
    echo "Xcode のコマンドラインツールを入れます。表示されるダイアログで「インストール」を押し、終わったらもう一度このコマンドを実行してください。"
    xcode-select --install
    exit 1
fi

# Rust（なければ入れる）
if ! command -v cargo >/dev/null 2>&1; then
    if [ -x "$HOME/.cargo/bin/cargo" ]; then
        PATH="$HOME/.cargo/bin:$PATH"
    else
        echo "Rust を入れます..."
        curl --proto '=https' --tlsv1.2 -sSf https://sh.rustup.rs | sh -s -- -y --profile minimal
        PATH="$HOME/.cargo/bin:$PATH"
    fi
fi

echo "名票作成をビルドしてインストールします（初回は 5〜10 分ほどかかります）..."
cargo install --git "$REPO" --locked --force meihyo

echo ""
echo "インストールしました。"
echo "  起動: ターミナルで  meihyo"
echo "        （CSV を開いた状態で起動するなら  meihyo 名票.csv）"
echo "  アンインストール:  cargo uninstall meihyo"

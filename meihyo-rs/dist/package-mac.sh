#!/bin/sh
# 配布用 DMG を作る（Mac で実行。GitHub Actions からも使う）
#   sh dist/package-mac.sh
# できるもの: dist/out/meihyo-mac.dmg（Apple Silicon / Intel 両対応）
set -e

cd "$(dirname "$0")/.."

VERSION=$(sed -n 's/^version = "\(.*\)"/\1/p' app/Cargo.toml | head -n 1)

rustup target add aarch64-apple-darwin x86_64-apple-darwin
cargo build --release --locked -p meihyo --target aarch64-apple-darwin
cargo build --release --locked -p meihyo --target x86_64-apple-darwin

OUT=dist/out
STAGE="$OUT/stage"
APP="$STAGE/名票作成.app"
rm -rf "$OUT"
mkdir -p "$APP/Contents/MacOS" "$APP/Contents/Resources"

lipo -create -output "$APP/Contents/MacOS/meihyo" \
    target/aarch64-apple-darwin/release/meihyo \
    target/x86_64-apple-darwin/release/meihyo

# アイコン
ICONSET="$OUT/meihyo.iconset"
mkdir -p "$ICONSET"
for size in 16 32 128 256 512; do
    sips -z "$size" "$size" app/assets/icon.png --setProperty format png --out "$ICONSET/icon_${size}x${size}.png" >/dev/null
    double=$((size * 2))
    sips -z "$double" "$double" app/assets/icon.png --setProperty format png --out "$ICONSET/icon_${size}x${size}@2x.png" >/dev/null
done
iconutil -c icns "$ICONSET" -o "$APP/Contents/Resources/meihyo.icns"

cat > "$APP/Contents/Info.plist" <<EOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0">
<dict>
    <key>CFBundleName</key><string>名票作成</string>
    <key>CFBundleDisplayName</key><string>名票作成</string>
    <key>CFBundleIdentifier</key><string>com.syodokai.meihyo</string>
    <key>CFBundleExecutable</key><string>meihyo</string>
    <key>CFBundleIconFile</key><string>meihyo</string>
    <key>CFBundlePackageType</key><string>APPL</string>
    <key>CFBundleShortVersionString</key><string>$VERSION</string>
    <key>CFBundleVersion</key><string>$VERSION</string>
    <key>LSMinimumSystemVersion</key><string>11.0</string>
    <key>NSHighResolutionCapable</key><true/>
</dict>
</plist>
EOF

# Apple の署名はないが、Apple Silicon で動かすには簡易署名が必要
codesign --force --deep --sign - "$APP"

ln -s /Applications "$STAGE/Applications"
cp dist/README.txt "$STAGE/使い方.txt"
cp fonts/IPA_Font_License_Agreement_v1.0.txt "$STAGE/"
mkdir -p "$STAGE/sample"
cp samples/sample_large.csv "$STAGE/sample/sample_44.csv"
cp -R samples/copybook "$STAGE/sample/copybook"

hdiutil create -volname "名票作成" -srcfolder "$STAGE" -format UDZO -ov "$OUT/meihyo-mac.dmg"
echo "作成しました: $OUT/meihyo-mac.dmg"

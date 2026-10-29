# 配布用 ZIP を作る（リリース時に実行）
#   powershell -ExecutionPolicy Bypass -File dist\package.ps1
# できるもの: dist\out\meihyo-windows.zip
# -NoBuild を付けると、ビルドせずに今の target\release\meihyo.exe を使う

param([switch]$NoBuild)

$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
Push-Location $root
try {
    if (-not $NoBuild) {
        cargo build --release -p meihyo
        if ($LASTEXITCODE -ne 0) { throw "ビルドに失敗しました。（アプリを起動したままだと上書きできません）" }
    }

    $out = Join-Path $PSScriptRoot "out"
    $stage = Join-Path $out "meihyo"
    if (Test-Path $out) { Remove-Item $out -Recurse -Force }
    New-Item -ItemType Directory -Path (Join-Path $stage "sample") | Out-Null

    Copy-Item "target\release\meihyo.exe" $stage
    Copy-Item "fonts\IPA_Font_License_Agreement_v1.0.txt" $stage
    Copy-Item (Join-Path $PSScriptRoot "README.txt") $stage
    Copy-Item "samples\sample_large.csv" (Join-Path $stage "sample\sample_44.csv")

    $zip = Join-Path $out "meihyo-windows.zip"
    # ZIP 内のファイル名は英数字だけにしている（Windows 標準の ZIP 作成では日本語名が文字化けするため）
    Compress-Archive -Path $stage -DestinationPath $zip
    Write-Host "作成しました: $zip" -ForegroundColor Green
} finally {
    Pop-Location
}

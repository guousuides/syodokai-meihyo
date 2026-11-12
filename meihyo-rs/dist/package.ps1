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

    # 法帖コピーの見本（ZIP で文字化けしないよう、写真は英数字の名前にして CSV も合わせる）
    $cb = Join-Path $stage "sample\copybook"
    New-Item -ItemType Directory -Path $cb | Out-Null
    $csv = [IO.File]::ReadAllText((Resolve-Path "samples\copybook\copybook.csv"), [Text.Encoding]::UTF8)
    $n = 0
    foreach ($img in Get-ChildItem "samples\copybook" -File | Where-Object { $_.Extension -match '^\.(jpg|jpeg|png)$' } | Sort-Object Name) {
        $n++
        $new = "photo$n$($img.Extension)"
        Copy-Item $img.FullName (Join-Path $cb $new)
        $key = ($img.BaseName -split ' - ')[0]
        $csv = $csv.Replace(",$key", ",photo$n")
    }
    [IO.File]::WriteAllText((Join-Path $cb "copybook.csv"), $csv, (New-Object Text.UTF8Encoding $true))

    $zip = Join-Path $out "meihyo-windows.zip"
    # ZIP 内のファイル名は英数字だけにしている（Windows 標準の ZIP 作成では日本語名が文字化けするため）
    Compress-Archive -Path $stage -DestinationPath $zip
    Write-Host "作成しました: $zip" -ForegroundColor Green

    # 配布用フォルダ（Google ドライブにそのままアップロードする）
    $desk = Join-Path ([Environment]::GetFolderPath("Desktop")) "名票作成アプリ"
    New-Item -ItemType Directory -Force -Path $desk | Out-Null
    Copy-Item $zip $desk -Force
    Copy-Item (Join-Path $PSScriptRoot "README.txt") (Join-Path $desk "使い方.txt") -Force
    Write-Host "配布用フォルダ: $desk" -ForegroundColor Green
} finally {
    Pop-Location
}

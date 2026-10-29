# 名票作成アプリ（Windows）のインストール
#
# 使い方（PowerShell に貼り付けて実行）:
#   irm https://raw.githubusercontent.com/guousuides/syodokai-meihyo/main/meihyo-rs/dist/install.ps1 | iex
#
# アンインストール:
#   & ([scriptblock]::Create((irm https://raw.githubusercontent.com/guousuides/syodokai-meihyo/main/meihyo-rs/dist/install.ps1))) -Uninstall

param(
    # 配布 ZIP の場所（URL かローカルのパス）。通常は GitHub の最新リリース。
    [string]$Source = "https://github.com/guousuides/syodokai-meihyo/releases/latest/download/meihyo-windows.zip",
    [switch]$Uninstall
)

$ErrorActionPreference = "Stop"
$appName = "名票作成"
$installDir = Join-Path $env:LOCALAPPDATA "Programs\meihyo"
$startMenu = Join-Path ([Environment]::GetFolderPath("Programs")) "$appName.lnk"
$desktop = Join-Path ([Environment]::GetFolderPath("Desktop")) "$appName.lnk"

# インストール先から起動しているアプリだけを閉じる
function Stop-Installed {
    Get-Process meihyo -ErrorAction SilentlyContinue |
        Where-Object { $_.Path -and $_.Path.StartsWith($installDir, [StringComparison]::OrdinalIgnoreCase) } |
        Stop-Process -Force
    Start-Sleep -Milliseconds 300
}

if ($Uninstall) {
    Stop-Installed
    foreach ($p in @($installDir, $startMenu, $desktop)) {
        if (Test-Path $p) { Remove-Item $p -Recurse -Force }
    }
    Write-Host "$appName をアンインストールしました。（文字調整・追加フォントの設定は %APPDATA%\syodokai に残っています）" -ForegroundColor Green
    return
}

Write-Host "$appName をインストールします..." -ForegroundColor Cyan
$tmp = Join-Path ([IO.Path]::GetTempPath()) ("meihyo-" + [Guid]::NewGuid())
New-Item -ItemType Directory -Path $tmp | Out-Null
try {
    $zip = Join-Path $tmp "meihyo.zip"
    if ($Source -match '^https?://') {
        Write-Host "  ダウンロード中: $Source"
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $ProgressPreference = "SilentlyContinue"
        Invoke-WebRequest -Uri $Source -OutFile $zip -UseBasicParsing
    } else {
        Copy-Item $Source $zip
    }

    # 起動中なら閉じてから上書きする
    Stop-Installed

    $extract = Join-Path $tmp "x"
    Expand-Archive -Path $zip -DestinationPath $extract -Force
    $exe = Get-ChildItem -Path $extract -Filter meihyo.exe -Recurse | Select-Object -First 1
    if (-not $exe) { throw "ZIP の中に meihyo.exe が見つかりません。" }

    if (Test-Path $installDir) { Remove-Item $installDir -Recurse -Force }
    New-Item -ItemType Directory -Path $installDir | Out-Null
    Copy-Item -Path (Join-Path $exe.DirectoryName "*") -Destination $installDir -Recurse -Force
    # インターネットから来たファイルの警告を外す
    Get-ChildItem $installDir -Recurse -File | Unblock-File

    $shell = New-Object -ComObject WScript.Shell
    foreach ($lnk in @($startMenu, $desktop)) {
        $s = $shell.CreateShortcut($lnk)
        $s.TargetPath = Join-Path $installDir "meihyo.exe"
        $s.WorkingDirectory = $installDir
        $s.Description = "Google フォームの CSV から書道展の名票 PDF を作ります"
        $s.Save()
    }

    Write-Host ""
    Write-Host "インストールしました。" -ForegroundColor Green
    Write-Host "  場所       : $installDir"
    Write-Host "  起動       : デスクトップかスタートメニューの「$appName」"
    Write-Host "  使い方     : $installDir\README.txt"
} finally {
    Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

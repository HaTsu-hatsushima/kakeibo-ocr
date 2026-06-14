param(
    [string]$ShortcutPath = 'C:\Users\sweet\OneDrive\デスクトップ\家計簿 R8.xlsx - ショートカット.lnk',
    [string]$ReceiptFolder = 'D:\5.Excel × Word ふぉる\家計簿 レシート保管庫\※未入力',
    [string]$DoneFolder,
    [int]$BatchSize = 10
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'mio_status.ps1')

try {
    if (-not (Test-Path -LiteralPath $ReceiptFolder)) {
        throw "入力フォルダが見つかりません: $ReceiptFolder"
    }

    if (-not $DoneFolder) {
        $DoneFolder = Join-Path $ReceiptFolder 'done'
    }

    if (-not (Test-Path -LiteralPath $ShortcutPath)) {
        throw "ショートカットが見つかりません: $ShortcutPath"
    }

    $ws = New-Object -ComObject WScript.Shell
    $target = $ws.CreateShortcut($ShortcutPath).TargetPath
    if (-not (Test-Path -LiteralPath $target)) {
        throw "Excel本体が見つかりません: $target"
    }

    $scriptPath = Join-Path $PSScriptRoot 'receipt_to_kakeibo.py'
    if (-not (Test-Path -LiteralPath $scriptPath)) {
        throw "Pythonスクリプトが見つかりません: $scriptPath"
    }

    Write-Host "対象Excel: $target"
    Write-Host "入力フォルダ: $ReceiptFolder"
    Write-Host "完了移動先: $DoneFolder"
    Write-Host "モード: 一括自動入力（対象外レシートは失敗としてスキップ）"
    Write-Host "小分け件数: $BatchSize (0なら全件)"

    python $scriptPath --image-dir $ReceiptFolder --done-dir $DoneFolder --ext "jpg,jpeg,png" --batch-size $BatchSize --file $target --backup --auto-store --non-interactive --auto-crop --crop-margin 8
    if ($LASTEXITCODE -ne 0) {
        throw "レシートOCR一括処理スクリプトが終了コード $LASTEXITCODE を返しました。"
    }

    Invoke-MioStatus -ScriptName 'status:done:kakeibo'
} catch {
    Invoke-MioStatus -ScriptName 'status:error:kakeibo'
    Write-Error $_
    exit 1
}

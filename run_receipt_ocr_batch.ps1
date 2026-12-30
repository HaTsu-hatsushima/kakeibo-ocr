param(
    [string]$Workbook,
    [string]$ShortcutPath,
    [string]$ReceiptFolder,
    [string]$PlanOut,
    [string]$ApprovedPlan,
    [switch]$Move,
    [switch]$SkipArchive,
    [ValidateRange(0, 2147483647)][int]$BatchSize = 10
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'mio_status.ps1')
try {
    if (-not $ReceiptFolder -or (-not $Workbook -and -not $ShortcutPath)) {
        $settings = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'field-spec.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    }
    if (-not $ReceiptFolder) { $ReceiptFolder = $settings.production_targets.receipt_root }
    if (-not $Workbook -and -not $ShortcutPath) { $Workbook = $settings.production_targets.workbook }
    if (-not $Workbook) {
        if (-not (Test-Path -LiteralPath $ShortcutPath -PathType Leaf)) {
            throw 'Excel shortcut not found. Pass -Workbook explicitly.'
        }
        $shell = New-Object -ComObject WScript.Shell
        $Workbook = $shell.CreateShortcut($ShortcutPath).TargetPath
    }
    $ocr = Join-Path $PSScriptRoot 'receipt_to_kakeibo.py'
    $options = @('--file', $Workbook, '--image-dir', $ReceiptFolder, '--batch-size', $BatchSize, '--auto-crop')
    if ($PlanOut) { $options += @('--plan-out', $PlanOut) }
    if ($ApprovedPlan) { $options += @('--approved-plan', $ApprovedPlan) }
    if ($Move) { $options += '--move' }
    if ($SkipArchive) { $options += '--skip-archive' }
    python $ocr @options
    if ($LASTEXITCODE -ne 0) { throw "Kakeibo exited with code $LASTEXITCODE" }
    if ($ApprovedPlan) { Invoke-MioStatus -ScriptName 'status:done:kakeibo' }
} catch {
    Invoke-MioStatus -ScriptName 'status:error:kakeibo'
    Write-Error $_
    exit 1
}

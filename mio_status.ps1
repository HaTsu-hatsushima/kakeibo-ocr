function Invoke-MioStatus {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ScriptName
    )

    $petPath = Join-Path $PSScriptRoot 'desktop-pet'
    if (-not (Test-Path -LiteralPath $petPath)) {
        return
    }

    Push-Location $petPath
    try {
        & npm.cmd run $ScriptName *> $null
    } catch {
        # Ignore Mio notification failures so the main automation can report its own result.
    } finally {
        Pop-Location
    }
}

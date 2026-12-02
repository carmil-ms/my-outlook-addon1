[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$configPath = Join-Path $PSScriptRoot 'iisexpress.config'
$iisExpressPath = Join-Path $env:ProgramFiles 'IIS Express\iisexpress.exe'
$outputPath = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot '..\..')).Path

if (-not (Test-Path -LiteralPath $configPath -PathType Leaf)) {
    throw "IIS Express configuration not found: $configPath"
}
if (-not (Test-Path -LiteralPath $iisExpressPath -PathType Leaf)) {
    throw "IIS Express is not installed at: $iisExpressPath"
}

$previousRoot = $env:OUTLOOK_ADDON_ROOT
try {
    $env:OUTLOOK_ADDON_ROOT = $outputPath
    Write-Host "Serving $outputPath at https://localhost:44300"
    Write-Host 'Keep this window open while using the add-in. Press Ctrl+C to stop.'
    Write-Host 'Certificate bindings and trust are not changed by this script.'
    & $iisExpressPath "/config:$configPath" '/site:OutlookMessageLink' '/systray:false'
    if ($LASTEXITCODE -ne 0) {
        throw "IIS Express exited with code $LASTEXITCODE."
    }
} finally {
    [Environment]::SetEnvironmentVariable('OUTLOOK_ADDON_ROOT', $previousRoot, 'Process')
}

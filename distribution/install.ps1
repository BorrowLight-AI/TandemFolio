param(
    [switch]$Check,
    [switch]$Update,
    [ValidateSet('codex', 'antigravity', 'all')]
    [string]$Target = 'codex'
)
$ErrorActionPreference = 'Stop'

if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
    throw 'Install Node.js 22.12+ from https://nodejs.org/, then reopen PowerShell.'
}
& node (Join-Path $PSScriptRoot 'verify.mjs')
if ($LASTEXITCODE -ne 0) { throw 'Bundle verification failed.' }
if ($Check) { exit 0 }

function Install-CodexTarget {
    # Prefer the npm .cmd shim so npm's codex.ps1 does not require a policy change.
    $codex = Get-Command codex.cmd -ErrorAction SilentlyContinue
    if (-not $codex) { $codex = Get-Command codex -ErrorAction SilentlyContinue }
    if (-not $codex) { throw 'Codex CLI is required. Install it, then run this script again.' }
    & $codex.Source --version
    if ($LASTEXITCODE -ne 0) { throw 'Codex CLI could not start.' }
    if (-not $Update) {
        & $codex.Source plugin marketplace add $PSScriptRoot
        if ($LASTEXITCODE -ne 0) { throw 'Could not register the TandemFolio marketplace.' }
    }
    & $codex.Source plugin add 'tandemfolio@tandemfolio-releases'
    if ($LASTEXITCODE -ne 0) { throw 'Could not install the TandemFolio plugin.' }
    Write-Host 'TandemFolio installed for Codex. Keep this folder in place and start a new Codex task.'
}

function Install-AntigravityTarget {
    $agySource = Join-Path $PSScriptRoot 'antigravity\tandemfolio'
    if (-not (Test-Path (Join-Path $agySource 'plugin.json'))) {
        throw 'Antigravity plugin bundle is missing from this release package.'
    }
    $agyDest = if ($env:TANDEMFOLIO_ANTIGRAVITY_PLUGIN_DIR) {
        $env:TANDEMFOLIO_ANTIGRAVITY_PLUGIN_DIR
    } else {
        Join-Path $HOME '.gemini\config\plugins\tandemfolio'
    }
    $destParent = Split-Path -Parent $agyDest
    $destName = Split-Path -Leaf $agyDest
    New-Item -ItemType Directory -Force -Path $destParent | Out-Null
    $stagingDir = Join-Path $destParent (".{0}.staging-{1}" -f $destName, $PID)
    if (Test-Path $stagingDir) { Remove-Item -Recurse -Force $stagingDir }
    try {
        Copy-Item -Recurse -Force $agySource $stagingDir
        if (-not (Test-Path (Join-Path $stagingDir 'plugin.json')) -or -not (Test-Path (Join-Path $stagingDir 'mcp_config.json'))) {
            throw 'Antigravity staging verification failed.'
        }
        if (Test-Path $agyDest) { Remove-Item -Recurse -Force $agyDest }
        Move-Item -Path $stagingDir -Destination $agyDest
    } finally {
        if (Test-Path $stagingDir) { Remove-Item -Recurse -Force $stagingDir }
    }
    Write-Host "TandemFolio installed for Antigravity at $agyDest."
}

if ($Target -eq 'codex' -or $Target -eq 'all') {
    Install-CodexTarget
}
if ($Target -eq 'antigravity' -or $Target -eq 'all') {
    Install-AntigravityTarget
}

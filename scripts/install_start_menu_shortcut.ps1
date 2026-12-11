$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
$releaseExe = Join-Path $repoRoot "target\release\excel_combine.exe"

if (-not (Test-Path $releaseExe)) {
    Write-Error "Release binary not found at $releaseExe. Run 'cargo build --release' first."
}

$startMenuDir = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs"
$shortcutPath = Join-Path $startMenuDir "Excel & CSV Combiner & Splitter.lnk"

$wshShell = New-Object -ComObject WScript.Shell
$shortcut = $wshShell.CreateShortcut($shortcutPath)
$shortcut.TargetPath = $releaseExe
$shortcut.WorkingDirectory = Split-Path -Parent $releaseExe
$shortcut.IconLocation = "$releaseExe,0"
$shortcut.Description = "Excel & CSV Combiner & Splitter"
$shortcut.Save()

Write-Host "Start Menu shortcut created at: $shortcutPath"

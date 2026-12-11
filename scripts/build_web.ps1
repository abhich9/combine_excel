param(
    [switch]$IncludeDesktopBundle,
    [switch]$RebuildDesktop
)

$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $PSScriptRoot
Push-Location $repoRoot

try {
    if ($RebuildDesktop) {
        Write-Host "Building native Windows desktop binary..."
        cargo build --release
        if ($LASTEXITCODE -ne 0) { throw "Desktop cargo build failed." }
    }

    Write-Host "Building Rust WASM module..."
    wasm-pack build crates/wasm --target web --out-dir ../../web/src/wasm
    if ($LASTEXITCODE -ne 0) { throw "wasm-pack build failed." }

    $downloadsDir = Join-Path $repoRoot "web\public\downloads"
    if ($IncludeDesktopBundle) {
        $exePath = Join-Path $repoRoot "target\release\excel_combine.exe"
        if (-not (Test-Path $exePath)) {
            throw "Desktop executable not found at $exePath. Run with -RebuildDesktop or 'cargo build --release' first."
        }

        New-Item -ItemType Directory -Force -Path $downloadsDir | Out-Null
        $stageDir = Join-Path $env:TEMP "excel_combine_dist_stage"
        if (Test-Path $stageDir) { Remove-Item $stageDir -Recurse -Force }
        New-Item -ItemType Directory -Force -Path $stageDir | Out-Null

        Copy-Item $exePath (Join-Path $stageDir "excel_combine.exe")
        Copy-Item (Join-Path $repoRoot "README.md") (Join-Path $stageDir "README.md")
        Copy-Item (Join-Path $repoRoot "scripts\install_start_menu_shortcut.ps1") (Join-Path $stageDir "install_start_menu_shortcut.ps1")

        $zipName = "ExcelCombine-Windows-x64.zip"
        $zipPath = Join-Path $downloadsDir $zipName
        if (Test-Path $zipPath) { Remove-Item $zipPath -Force }
        Compress-Archive -Path (Join-Path $stageDir "*") -DestinationPath $zipPath
        Remove-Item $stageDir -Recurse -Force

        $cargoToml = Get-Content (Join-Path $repoRoot "Cargo.toml") -Raw
        $version = if ($cargoToml -match 'version\s*=\s*"([^"]+)"') { $Matches[1] } else { "1.1.0" }
        $zipSize = (Get-Item $zipPath).Length
        $zipHash = (Get-FileHash -Path $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()

        $manifest = @{
            version = "v$version"
            filename = $zipName
            url = "./downloads/$zipName"
            sizeBytes = $zipSize
            sha256 = $zipHash
            platform = "windows-x64"
        } | ConvertTo-Json
        Set-Content -Path (Join-Path $downloadsDir "manifest.json") -Value $manifest -Encoding UTF8
        Write-Host "Bundled desktop archive: $zipPath ($zipSize bytes, sha256: $zipHash)"
    }

    Write-Host "Building web frontend..."
    Push-Location (Join-Path $repoRoot "web")
    try {
        if (-not (Test-Path "node_modules")) {
            npm ci
            if ($LASTEXITCODE -ne 0) { throw "npm ci failed." }
        }
        npm run build
        if ($LASTEXITCODE -ne 0) { throw "npm run build failed." }
    } finally {
        Pop-Location
    }

    Write-Host "Web build ready at: $(Join-Path $repoRoot 'web\dist')"
} finally {
    Pop-Location
}

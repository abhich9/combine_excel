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
        $exeName = "ExcelCombine-Windows-x64.exe"
        $destExePath = Join-Path $downloadsDir $exeName
        Copy-Item $exePath $destExePath -Force

        $cargoToml = Get-Content (Join-Path $repoRoot "Cargo.toml") -Raw
        $version = if ($cargoToml -match 'version\s*=\s*"([^"]+)"') { $Matches[1] } else { "1.1.0" }
        $exeSize = (Get-Item $destExePath).Length
        $exeHash = (Get-FileHash -Path $destExePath -Algorithm SHA256).Hash.ToLowerInvariant()

        $manifest = @{
            version = "v$version"
            filename = $exeName
            url = "./downloads/$exeName"
            sizeBytes = $exeSize
            sha256 = $exeHash
            platform = "windows-x64"
        } | ConvertTo-Json
        Set-Content -Path (Join-Path $downloadsDir "manifest.json") -Value $manifest -Encoding UTF8
        Write-Host "Bundled desktop executable: $destExePath ($exeSize bytes, sha256: $exeHash)"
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

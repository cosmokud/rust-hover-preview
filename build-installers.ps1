$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $repoRoot

# WHY: Windows cannot replace a running exe, so the link would fail with "Access is denied"
# at the very end of the build. Runs here, not in `build.rs`: a build script cannot tell a
# final binary build from `cargo test --release`, and tests must not kill the app.
function Stop-RunningApp {
    $null = & taskkill /F /IM rust-hover-preview.exe 2>$null
    if ($LASTEXITCODE -eq 0) {
        Write-Host "Stopped the running rust-hover-preview.exe so the link can replace it."
    }
}

if (-not (Get-Command cargo-packager -ErrorAction SilentlyContinue)) {
    Write-Host "cargo-packager not found. Installing with cargo..."
    cargo install cargo-packager --locked --version 0.11.8
    if ($LASTEXITCODE -ne 0) {
        exit $LASTEXITCODE
    }
}

$localAppData = [System.Environment]::GetFolderPath("LocalApplicationData")
$packagerToolsRoot = Join-Path $localAppData ".cargo-packager"
try {
    New-Item -ItemType Directory -Force -Path $packagerToolsRoot | Out-Null
}
catch {
    Write-Error @"
cargo-packager needs write access to its Windows tool cache:
$packagerToolsRoot

Windows denied access before installer generation could start. Run this script from
a normal, non-sandboxed PowerShell session for your user, or grant your current
user write access to Local AppData.

Original error:
$($_.Exception.Message)
"@
    exit 1
}

Write-Host "Using cargo-packager tool cache:"
Write-Host $packagerToolsRoot

# `--profile github` (Cargo.toml `[profile.github]`): fat LTO; the binary lands in
# `target/github`, where `package.metadata.packager.binaries-dir` looks. Local
# `cargo build --release` uses thin LTO and `target/release`.
Write-Host "Building NSIS installer..."

# INVARIANT: keep the packaging pipeline in this checkout's `target/`. `binaries-dir`/`out-dir`
# in Cargo.toml are relative to the workspace root and CI uploads from `target/packager`.
# cargo-packager 0.11.8 ignores --binaries-dir/--out-dir, so overriding CARGO_TARGET_DIR is
# what opts out of a machine-local shared target dir (`.cargo/config.toml` optional include).
$env:CARGO_TARGET_DIR = Join-Path $repoRoot "target"
Stop-RunningApp
cargo packager --profile github --formats nsis
if ($LASTEXITCODE -ne 0) {
    exit $LASTEXITCODE
}

$outputDir = Join-Path $repoRoot "target\packager"
$resolvedOutputDir = [System.IO.Path]::GetFullPath($outputDir)

# CONTRACT: portable zip = `rust-hover-preview.exe` + `custom_preview_hook.dll`. The hook
# loader (`src/ui/preview_window/custom_preview.rs::find_hook_dll` -> `src/paths.rs::hook_dll`)
# checks beside the exe first; without the DLL an `InProcessHook` capture falls back to
# `InvisibleLayered` in `src/ui/preview_window/custom_preview.rs::launch_with_hook`.
$version = (& cargo metadata --format-version 1 --no-deps | ConvertFrom-Json).packages |
    Where-Object { $_.name -eq "rust-hover-preview" } |
    Select-Object -ExpandProperty version
if ($LASTEXITCODE -ne 0 -or -not $version) {
    Write-Error "cargo metadata could not say what version this tree is"
    exit 1
}

$portable = Join-Path $resolvedOutputDir "rust-hover-preview_${version}_x64-portable.zip"
if (Test-Path -LiteralPath $portable) {
    Remove-Item -LiteralPath $portable
}
$portableFiles = @("rust-hover-preview.exe", "custom_preview_hook.dll") | ForEach-Object {
    Join-Path $repoRoot "target\github\$_"
}
foreach ($file in $portableFiles) {
    if (-not (Test-Path -LiteralPath $file)) {
        Write-Error "$file was not built, so the portable zip would not be one"
        exit 1
    }
}
Compress-Archive -LiteralPath $portableFiles -DestinationPath $portable -CompressionLevel Optimal
# CONTRACT: `.portable` beside the exe makes `src/paths.rs::data_root` return
# `<exe_dir>/rust-hover-preview` for config.ini, theme, lang, engines, webview, libreoffice,
# cli-office, .env.local and the hook DLL folder instead of %APPDATA%/%LOCALAPPDATA%. Only its
# existence is checked, contents ignored; it must be in every portable zip, or the unzipped
# copy is an installed-layout app, not a portable one.
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$archive = [System.IO.Compression.ZipFile]::Open($portable, 'Update')
try {
    $zipEntry = $archive.CreateEntry('.portable')
    $zipEntry.LastWriteTime = [System.DateTimeOffset]::Now
}
finally {
    $archive.Dispose()
}
Write-Host ""
Write-Host "Portable zip:"
Write-Host (" - " + $portable)

Write-Host ""
Write-Host "Installers generated in:"
Write-Host $resolvedOutputDir

if (-not (Test-Path -LiteralPath $resolvedOutputDir)) {
    Write-Warning "Output directory was not created. No installers were found."
    exit 0
}

$installers = Get-ChildItem -LiteralPath $resolvedOutputDir -File |
    Where-Object { $_.Extension -eq ".exe" }

if (-not $installers) {
    Write-Warning "No .exe installers were found in the output directory."
    exit 0
}

$installers | ForEach-Object { Write-Host (" - " + $_.FullName) }
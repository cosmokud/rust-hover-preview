$ErrorActionPreference = "Stop"

$repoRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $repoRoot

# Regenerates third-party attribution (LICENSES/, NOTICES/, THIRD-PARTY.md) from the Cargo
# dependency tree via `cargo tribute --locked` and `tribute.toml`. Run after Cargo.lock changes
# and commit the files listed below; to check only, run `cargo tribute --check` (see `tribute.toml`).

if (-not (Get-Command cargo -ErrorAction SilentlyContinue)) {
    Write-Host "cargo was not found. Install Rust from https://rustup.rs and run this script again."
    exit 1
}

if (-not (Get-Command cargo-tribute -ErrorAction SilentlyContinue)) {
    Write-Host "cargo-tribute was not found. Installing it with cargo..."
    cargo install cargo-tribute --locked
    if ($LASTEXITCODE -ne 0) {
        Write-Host "Could not install cargo-tribute."
        exit $LASTEXITCODE
    }
}

Write-Host "Updating third-party attribution..."
cargo tribute --locked
if ($LASTEXITCODE -ne 0) {
    Write-Host "cargo tribute failed with exit code $LASTEXITCODE."
    exit $LASTEXITCODE
}

$changed = git status --short -- LICENSES NOTICES THIRD-PARTY.md

if ($changed) {
    Write-Host ""
    Write-Host "These generated files changed. Commit them:"
    $changed | ForEach-Object { Write-Host ("  " + $_) }
}
else {
    Write-Host "Attribution is already current. Nothing to commit."
}

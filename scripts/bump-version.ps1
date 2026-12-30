# Bumps the app version in the three files that must agree and opens the matching changelog section.
#
# INVARIANT: `Cargo.toml::package.version`, the `rust-hover-preview` `[[package]]` entry in
# `Cargo.lock`, and a `## [X.Y.Z]` heading in `CHANGELOG.md` carry the same version. Cargo exposes
# the manifest version as `CARGO_PKG_VERSION` (crate, `build.rs`/`winres` exe version block) and
# `build-installers.ps1` reads it from `cargo metadata`; a stale `Cargo.lock` is rewritten by a
# normal cargo build and rejected under `--locked`.
#
# CONTRACT: deploy gates (`.github/workflows/deploy.yml`, `.github/workflows/manual-deploy.yml`,
# `.github/workflows/test-deploy.yml`) compare the tag/ref with `Cargo.toml` and require a
# `## [<version>]` heading in `CHANGELOG.md` (release notes come from that section); they do not
# inspect `Cargo.lock`.
#
# Default `-Version` is current patch + 1, pre-release suffix dropped (`X.Y.Z-suffix` ->
# `X.Y.(Z+1)`). Explicit `-Version` accepts `X.Y.Z` or `X.Y.Z-suffix` (`[0-9A-Za-z.]+`, the deploy
# path's version shape).
#
# Non-interactive; writes UTF-8 without BOM and preserves existing newlines verbatim (a new
# CHANGELOG heading uses CRLF if `CHANGELOG.md` contains any CRLF, else LF).
# ORDER: every check runs before any write, so a failed check leaves all three files untouched.
[CmdletBinding()]
param(
    # Version to set: `X.Y.Z` or `X.Y.Z-suffix` (`[0-9A-Za-z.]+`). Default: current `[package]`
    # version's patch + 1, dropping any pre-release suffix.
    [string]$Version
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

if (Get-Variable -Name PSStyle -ErrorAction SilentlyContinue) {
    $PSStyle.OutputRendering = "PlainText"
}

$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

$cargoPath = Join-Path $repoRoot "Cargo.toml"
$lockPath = Join-Path $repoRoot "Cargo.lock"
$changelogPath = Join-Path $repoRoot "CHANGELOG.md"
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Read-Text([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) {
        throw "$Path is missing"
    }
    return [System.IO.File]::ReadAllText($Path)
}

function Write-Text([string]$Path, [string]$Text) {
    [System.IO.File]::WriteAllText($Path, $Text, $utf8)
}

# Slice only the `[package]` table (up to the next `[` header) so no dependency's `version` line
# can be mistaken for the package's.
$cargoText = Read-Text $cargoPath
$packageMatch = [regex]::Match($cargoText, '(?m)^\[package\]\s*$')
if (-not $packageMatch.Success) {
    throw "Cargo.toml has no [package] table"
}
$packageStart = $packageMatch.Index
$nextTable = [regex]::Match($cargoText.Substring($packageStart + 1), '(?m)^\[')
$packageText = if ($nextTable.Success) {
    $cargoText.Substring($packageStart, $nextTable.Index + 1)
}
else {
    $cargoText.Substring($packageStart)
}
$versionMatch = [regex]::Match($packageText, '(?m)^version\s*=\s*"([^"]+)"')
if (-not $versionMatch.Success) {
    throw "Cargo.toml [package] has no version"
}
$current = $versionMatch.Groups[1].Value

if (-not $Version) {
    $parts = [regex]::Match($current, '^(\d+)\.(\d+)\.(\d+)(?:-.+)?$')
    if (-not $parts.Success) {
        throw "Cargo.toml version '$current' is not X.Y.Z; pass -Version explicitly"
    }
    $Version = "{0}.{1}.{2}" -f $parts.Groups[1].Value, $parts.Groups[2].Value, ([int]$parts.Groups[3].Value + 1)
}

if ($Version -notmatch '^[0-9]+\.[0-9]+\.[0-9]+(-[0-9A-Za-z.]+)?$') {
    throw "Version '$Version' is not X.Y.Z (or X.Y.Z-suffix)"
}
if ($Version -eq $current) {
    throw "Version is already $current"
}

# Cargo.toml: replace the first `version = "..."` inside the extracted `[package]` slice only.
$packageVersionRegex = New-Object System.Text.RegularExpressions.Regex('(?m)^version\s*=\s*"[^"]+"')
$newPackageText = $packageVersionRegex.Replace($packageText, 'version = "' + $Version + '"', 1)
$newCargo = $cargoText.Substring(0, $packageStart) +
    $newPackageText +
    $cargoText.Substring($packageStart + $packageText.Length)

# Cargo.lock: replace the root package's version; pattern assumes Cargo's emit order: a
# `[[package]]` block with `name = "rust-hover-preview"` immediately followed by `version = "..."`.
$lockText = Read-Text $lockPath
$lockPattern = '(?m)^(\[\[package\]\]\r?\nname = "rust-hover-preview"\r?\nversion = ")[^"]+(")'
if (-not [regex]::IsMatch($lockText, $lockPattern)) {
    throw 'Cargo.lock has no rust-hover-preview package entry'
}
$newLock = [regex]::Replace($lockText, $lockPattern, { param($m) $m.Groups[1].Value + $Version + $m.Groups[2].Value })

# CHANGELOG.md: refuse if a `## [<Version>]` heading exists anywhere; else insert
# `## [<Version>] - Unreleased` + blank line right after the `# Changelog` title (must be first).
$changelogText = Read-Text $changelogPath
if ([regex]::IsMatch($changelogText, '(?m)^## \[' + [regex]::Escape($Version) + '\]')) {
    throw "CHANGELOG.md already has a section for $Version"
}
$titleMatch = [regex]::Match($changelogText, '^# Changelog(\r?\n)(\r?\n)?')
if (-not $titleMatch.Success) {
    throw "CHANGELOG.md does not start with '# Changelog'"
}
$eol = if ($changelogText.Contains("`r`n")) { "`r`n" } else { "`n" }
$heading = '## [' + $Version + '] - Unreleased' + $eol + $eol
$newChangelog = $changelogText.Substring(0, $titleMatch.Length) + $heading +
    $changelogText.Substring($titleMatch.Length)

Write-Text $cargoPath $newCargo
Write-Text $lockPath $newLock
Write-Text $changelogPath $newChangelog

Write-Host "bump-version: $current -> $Version"
Write-Host "  Cargo.toml, Cargo.lock and CHANGELOG.md updated"

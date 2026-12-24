# Bumps the app's patch version and opens the matching changelog section.
#
# The version this app is lives in three files that must agree: `[package] version` in
# `Cargo.toml`, the same package's entry in `Cargo.lock`, and a `## [X.Y.Z]` heading in
# `CHANGELOG.md` (the deploy workflow checks the tag against all of them, and extracts the
# release notes from that heading). `build.rs` and the packagers read the version from cargo, so
# these three are the whole edit.
#
# The default bump is the patch number: 0.6.15 becomes 0.6.16. An explicit version can be given
# with `-Version` when the bump is not the next patch.
#
# Nothing here is interactive. Line endings of each file are kept as they are (Cargo.toml and
# CHANGELOG.md are CRLF, Cargo.lock is LF), and a file is only written after every check passes.
[CmdletBinding()]
param(
    # The version to set, as X.Y.Z. Default: the current version with its patch number plus one.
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

# The package version, taken from the `[package]` table only so a dependency's version line can
# never be mistaken for it.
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

# Cargo.toml: replace the one version line inside [package].
$packageVersionRegex = New-Object System.Text.RegularExpressions.Regex('(?m)^version\s*=\s*"[^"]+"')
$newPackageText = $packageVersionRegex.Replace($packageText, 'version = "' + $Version + '"', 1)
$newCargo = $cargoText.Substring(0, $packageStart) +
    $newPackageText +
    $cargoText.Substring($packageStart + $packageText.Length)

# Cargo.lock: replace the version of this app's own package entry.
$lockText = Read-Text $lockPath
$lockPattern = '(?m)^(\[\[package\]\]\r?\nname = "rust-hover-preview"\r?\nversion = ")[^"]+(")'
if (-not [regex]::IsMatch($lockText, $lockPattern)) {
    throw 'Cargo.lock has no rust-hover-preview package entry'
}
$newLock = [regex]::Replace($lockText, $lockPattern, { param($m) $m.Groups[1].Value + $Version + $m.Groups[2].Value })

# CHANGELOG.md: open a new section right under the title. Refuse a version that already has one.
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

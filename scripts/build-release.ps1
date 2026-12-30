# Release build wrapper that guarantees the exe at the shared target dir is *this* checkout's.
#
# With `git config rhp.targetDir` set, all checkouts on the machine share one target dir
# (`.cargo/config.toml` includes git-ignored `.cargo/target-dir.local.toml`, written by
# `.githooks/post-checkout`). The single top-level `release/rust-hover-preview.exe` holds
# whichever checkout linked last; cargo ignores that artifact's mtime, and this checkout's own
# unit can stay fresh against its own last build, so a plain `cargo build --release` here can
# do nothing and leave the other tree's exe in place. Launching it runs that tree's code.
#
# `build.rs` stamps the commit into the exe's version block (`(Get-Item <exe>).VersionInfo.Comments`).
# When that stamp is not this checkout's HEAD, the script touches `src/main.rs` (dirties the crate
# via `cargo:rerun-if-changed=src`) and `build.rs` (dirties the build script via
# `cargo:rerun-if-changed=build.rs`) so cargo regenerates the stamp resource and relinks. After
# the build a stamp mismatch throws instead of launching a foreign binary.
#
# Stopping a running copy so the link can replace its exe belongs here and in `build-installers.ps1`,
# not `build.rs`: a build script cannot tell `cargo build --release` from `cargo test --release`,
# and tests must not kill the app.
#
# Non-interactive: `cargo metadata` and `git` are captured to variables, cargo build output streams
# to the console, and `-Run` starts the verified exe.
[CmdletBinding()]
param(
    # Start the verified exe (`Start-Process`) after a passing build, like a shell `start`.
    [switch]$Run,

    # Remaining arguments splatted unchanged onto `cargo build --release`.
    [Parameter(ValueFromRemainingArguments = $true)]
    [string[]]$Rest
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# GOTCHA: `$PSStyle` exists only on PowerShell 7.2+; the guard keeps Windows PowerShell 5.1
# working. `CARGO_TERM_COLOR=never` keeps cargo's own output plain (no ANSI color).
if (Get-Variable -Name PSStyle -ErrorAction SilentlyContinue) {
    $PSStyle.OutputRendering = "PlainText"
}
$env:CARGO_TERM_COLOR = "never"

$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

# UNIT: elapsed seconds, one decimal + "s"; InvariantCulture forces "." on any host locale.
function Format-Elapsed([TimeSpan]$Span) {
    $seconds = $Span.TotalSeconds.ToString("0.0", [System.Globalization.CultureInfo]::InvariantCulture)
    return "$seconds" + "s"
}

# Same string as `build.rs::the_commit`: `git rev-parse --short HEAD` trimmed, or `unknown` when
# git fails or prints nothing (source tarball).
function Get-Commit {
    $commit = $null
    try {
        $commit = & git rev-parse --short HEAD 2>$null
    }
    catch {
        return "unknown"
    }
    if ($LASTEXITCODE -ne 0 -or -not $commit) {
        return "unknown"
    }
    return "$commit".Trim()
}

# Version-block `Comments` (`build.rs` bakes the commit there), or `""` when the exe is absent;
# `""` compares unequal to any HEAD stamp and takes the dirty/rebuild path.
function Get-Stamp([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path)) {
        return ""
    }
    return "" + (Get-Item -LiteralPath $Path).VersionInfo.Comments
}

# WHY: Windows will not overwrite a running binary, so the link would fail with "Access is denied"
# at the very end of the build; quiet when no copy is running (taskkill exits nonzero).
# GOTCHA: `taskkill /F /IM rust-hover-preview.exe` matches every process with that image name
# machine-wide, including another checkout's or an installed copy.
function Stop-RunningApp {
    $null = & taskkill /F /IM rust-hover-preview.exe 2>$null
    if ($LASTEXITCODE -eq 0) {
        Write-Host "build-release: stopped the running rust-hover-preview.exe so the link can replace it"
    }
}

$metadata = & cargo metadata --format-version 1 --no-deps | ConvertFrom-Json
if ($LASTEXITCODE -ne 0) {
    exit $LASTEXITCODE
}
$exe = Join-Path (Join-Path $metadata.target_directory "release") "rust-hover-preview.exe"

$head = Get-Commit
$stamp = Get-Stamp $exe

if ($stamp -ne $head) {
    Write-Host ("build-release: the exe was '{0}' and this checkout is '{1}', so it is rebuilt" -f $stamp, $head)
    # Dirty this checkout's inputs so cargo recompiles: the shared artifact's mtime does not count.
    #
    # Touch both: `src/main.rs` dirties the crate, while `build.rs` dirties the build script that
    # generates the stamp resource (`winres` `Comments`). Touching only `src/main.rs` can recompile
    # the crate against an older build-script resource (empty/stale stamp), the mismatch this clears.
    (Get-Item -LiteralPath (Join-Path $repoRoot "src\main.rs")).LastWriteTime = Get-Date
    (Get-Item -LiteralPath (Join-Path $repoRoot "build.rs")).LastWriteTime = Get-Date
}
Stop-RunningApp

$clock = [System.Diagnostics.Stopwatch]::StartNew()
& cargo build --release @Rest | Out-Host
$code = $LASTEXITCODE
$clock.Stop()

if ($code -ne 0) {
    Write-Host ("build-release: cargo build --release failed after {0}" -f (Format-Elapsed $clock.Elapsed))
    exit $code
}

$stamp = Get-Stamp $exe
if ($stamp -ne $head) {
    throw ("the build left an exe stamped '{0}' where this checkout is '{1}': it is not this tree's binary, so it is not launched" -f $stamp, $head)
}

Write-Host ("build-release: {0} is '{1}', built in {2}" -f $exe, $stamp, (Format-Elapsed $clock.Elapsed))
if ($Run) {
    Start-Process -FilePath $exe
}
exit 0

# Local verification runner for the gates in .github/workflows/manual-ci.yml (fmt, clippy,
# tests) plus desktop-free integration targets; switch parameter sets select subsets. Stages
# run sequentially, cargo output streams live, and the first nonzero cargo exit ends the run
# with that same exit code. Non-interactive: no prompt, window, or pager.
[CmdletBinding(DefaultParameterSetName = "Full")]
param(
    # Fast: `cargo check --all-targets` then the three desktop-free integration targets only;
    # skips fmt, clippy and the bin test suite.
    [Parameter(ParameterSetName = "Fast")]
    [switch]$Fast,

    # Headless run: fmt, clippy, bin tests excluding `ui::` and `shell::` (`--skip` matches
    # test-path substrings), then the three targets in `$integration`. Does not run
    # `tests/language_files.rs`, which is not in `$integration`.
    [Parameter(ParameterSetName = "Full")]
    [switch]$Pure,

    # Run fmt + clippy, then `cargo test <Filter>` with the libtest substring filter; bypasses
    # the `$desktopDependent` skip list so one named test (including ui/shell) runs.
    [Parameter(ParameterSetName = "Filter")]
    [string]$Filter,

    # Skip the test stages; run fmt and clippy only.
    [Parameter(ParameterSetName = "Full")]
    [switch]$NoTest
)

$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# Keep output log-plain and child cargo uncoloured: `$PSStyle` exists only on PowerShell 7.2+
# (guard keeps 5.1 working); `CARGO_TERM_COLOR=never` is inherited by the cargo children.
if (Get-Variable -Name PSStyle -ErrorAction SilentlyContinue) {
    $PSStyle.OutputRendering = "PlainText"
}
$env:CARGO_TERM_COLOR = "never"

$repoRoot = Split-Path -Parent $PSScriptRoot
Set-Location $repoRoot

# Format elapsed as seconds with one decimal + "s" using InvariantCulture so the decimal point
# is always "." regardless of host locale.
function Format-Elapsed([TimeSpan]$Span) {
    $seconds = $Span.TotalSeconds.ToString("0.0", [System.Globalization.CultureInfo]::InvariantCulture)
    return "$seconds" + "s"
}

# Run one cargo stage, streaming its output live, then print one ok/FAILED line with elapsed
# time; returns cargo's exit code.
function Invoke-Stage {
    param([int]$Number, [int]$Total, [string]$Label, [string[]]$CargoArgs)

    $prefix = "[{0}/{1}] {2,-32}" -f $Number, $Total, $Label
    $clock = [System.Diagnostics.Stopwatch]::StartNew()
    # GOTCHA: pipe native stdout through Out-Host or it joins the function's return value and
    # `$failed` is no longer just the exit code. Stderr is not piped and streams directly.
    & cargo @CargoArgs | Out-Host
    $code = $LASTEXITCODE
    $clock.Stop()

    if ($code -eq 0) {
        Write-Host ("{0} ok {1,8}" -f $prefix, (Format-Elapsed $clock.Elapsed))
    }
    else {
        Write-Host ("{0} FAILED {1,8}" -f $prefix, (Format-Elapsed $clock.Elapsed))
        Write-Host ("         cargo {0}" -f ($CargoArgs -join " "))
    }

    return $code
}

# Three of the four integration targets under tests/ (language_files is excluded):
# - no_path_leaks: scans published files (tracked + untracked non-ignored, <= 2 MiB) and HEAD
#   commit messages/identities for profile-directory path shapes.
# - executable_icon: checks built exe carries its icon, version block, and supportedOS manifest.
# - no_window_reaches_the_desktop: scans src/ui/preview_window test modules for WS_VISIBLE
#   creates (except WS_CHILD) and activating ShowWindow calls.
# They are all of -Fast's test half and need no desktop or external engine.
$integration = @(
    "test",
    "--test", "no_path_leaks",
    "--test", "executable_icon",
    "--test", "no_window_reaches_the_desktop"
)

# Tests asserting live desktop behavior (foreground activation, Shell band/z-order, synthetic
# pointer hit-testing, player window placement); skipped only from the default full `cargo test`
# stage. .github/workflows/manual-ci.yml runs unfiltered `cargo test`; deploy workflows run only
# the no_path_leaks target. `-Filter` bypasses this skip list to run one test by name.
$desktopDependent = @(
    "a_host_activation_hands_the_keyboard_to_the_pin",
    "the_player_stands_over_the_pin_only_while_it_is_raised_over_it",
    "a_press_on_a_picture_bigger_than_its_window_carries_the_picture_rather_than_the_window",
    "a_dragged_mpv_pin_carries_its_players_window_on_every_move_step",
    "a_pinned_mpv_film_is_placed_by_a_tick_a_drag_and_a_monitor_pass",
    "a_left_border_and_a_right_border_stroke_each_land_the_edge_where_the_hand_put_it",
    "an_update_brings_a_pin_put_away_into_its_bubble_back_on_top",
    "a_seek_moves_the_second_and_not_the_picture_on_either_engine",
    "a_late_subtitle_swaps_nothing_and_rides_the_relaunch_the_user_asks_for"
)
$skips = @("--")
foreach ($name in $desktopDependent) { $skips += @("--skip", $name) }

$stages = @()

if ($Fast) {
    $stages += [pscustomobject]@{ Label = "check all targets"; Args = @("check", "--all-targets") }
    $stages += [pscustomobject]@{ Label = "integration targets"; Args = $integration }
}
else {
    $stages += [pscustomobject]@{ Label = "formatting"; Args = @("fmt", "--all", "--", "--check") }
    $stages += [pscustomobject]@{ Label = "clippy all targets"; Args = @("clippy", "--all-targets", "--", "-D", "warnings") }

    if (-not $NoTest) {
        if ($Filter) {
            $stages += [pscustomobject]@{ Label = "tests matching '$Filter'"; Args = @("test", $Filter) }
        }
        elseif ($Pure) {
            # Root package has no lib target (only src/main.rs): all in-crate `#[cfg(test)]`
            # modules compile into the one bin test binary, hence `--bin rust-hover-preview`
            # instead of `--lib`. The split is a runtime libtest filter, not compile-time:
            # `--skip ui:: --skip shell::` matches test-path substrings, so every test in those
            # modules (including non-window tests) is skipped; use `-Filter <name>` for one.
            # Modules outside those two roots are not statically guarded against window creation
            # here; no_window_reaches_the_desktop only scans src/ui/preview_window tests.
            $stages += [pscustomobject]@{
                Label = "suite without a desktop"
                Args  = @("test", "--bin", "rust-hover-preview", "--", "--skip", "ui::", "--skip", "shell::")
            }
            $stages += [pscustomobject]@{ Label = "integration targets"; Args = $integration }
        }
        else {
            $stages += [pscustomobject]@{ Label = "tests"; Args = @("test") + $skips }
        }
    }
}

$total = $stages.Count
$number = 0
$failed = 0
$stoppedAt = ""
$clock = [System.Diagnostics.Stopwatch]::StartNew()

foreach ($stage in $stages) {
    $number++
    $failed = Invoke-Stage -Number $number -Total $total -Label $stage.Label -CargoArgs $stage.Args
    if ($failed -ne 0) {
        $stoppedAt = $stage.Label
        break
    }
}

$clock.Stop()

if ($failed -ne 0) {
    $elapsed = Format-Elapsed $clock.Elapsed
    Write-Host ("verify: FAILED at [{0}/{1}] {2} after {3}" -f $number, $total, $stoppedAt, $elapsed)
    exit $failed
}

Write-Host ("verify: ok, {0} stages in {1}" -f $total, (Format-Elapsed $clock.Elapsed))
exit 0

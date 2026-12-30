//! Microsoft Office automation render tier for Word, Excel and PowerPoint: renders a
//! document's first page once into `document_cache`, and exports the whole document as one
//! PDF for a pin's Full Mode viewer.
//!
//! CONTRACT: hover page per family, drawn on the tier's STA worker thread —
//! `renderers::render_word` exports page 1..1 as PDF (`ExportAsFixedFormat`);
//! `renderers::render_excel` exports the first worksheet's first printed page as PDF through
//! Excel's print pipeline with the used range windowed to at most `renderers::PAGE_MAX_ROWS` x
//! `renderers::PAGE_MAX_COLUMNS` cells, and falls back to `renderers::copy_used_range_picture`
//! (PNG; legacy `document_cache::PageKind::Bmp` still read) when no printer is installed or on
//! the retry;
//! `renderers::render_powerpoint` exports slide 1 as PNG at `renderers::slide_export_width`
//! (clamped 640..=1920 = `renderers::MAX_SLIDE_EXPORT_WIDTH`). A hover render opens a
//! condensed first-pages copy when `office_condense::prepare_for_hover` can make one and falls
//! back to the original on the same engine, then to the original on a fresh instance
//! (`worker::render_request`); cache keys, failures and notifications always name the
//! original source.
//! CONTRACT: a whole-document request (`worker::request_whole` ->
//! `worker::render_whole_request`) opens the original source only — never the condensed copy
//! — and stores one PDF under the `-full` key (`worker::whole_key` =
//! `document_cache::whole_engine`). Dispatch is `renderers::render_word_whole` /
//! `render_excel_whole` / `render_powerpoint_whole`; Excel's whole export shares the print
//! pipeline (`renderers::printer_installed` gate) with no used-range window and no picture
//! fallback. `worker::WHOLE_REQUESTS`/`WHOLE_ACTIVE` are kept apart from the hover's
//! newest-wins `worker::REQUEST` slot, so a later hover cannot replace a pin's export and a
//! hover page is never the whole document.
//!
//! ORDER: no COM call runs on the hover/UI path. A hover stores its request and wakes the
//! worker (`worker::request`: `PostThreadMessageW(WM_OFFICE_RENDER)` or `worker::start_worker`),
//! while `src/readers/office_preview.rs::measure` shows the spinner box (`WAITING_BOX`); the
//! worker is an STA thread (`COINIT_APARTMENTTHREADED`) that pumps its own messages
//! (`worker::pump_messages`).
//!
//! GOTCHA: the user's Office is never disturbed. An attached instance — one already running
//! for the user, since Office apps are registered multiple-use — is `engines::Engine::attached`
//! and is never hidden, quit or ended; only `owned_pids` (processes this app started, see
//! `engines::end_owned_office`) are quit or ended. Word opens documents with `Visible=false` and
//! PowerPoint with `WithWindow=0`; only an owned app is hidden (`Visible=false`). `DisplayAlerts`
//! and `AutomationSecurity` are saved per render and restored by
//! `engines::Engine::restore_settings`, except across `Quit`, where alerts stay suppressed so
//! Word cannot pop a Save/Recovery dialog.
//! GOTCHA: a stuck engine must not wedge the app. COM calls cannot be cancelled or bounded;
//! the worker thread can be lost to an Office modal dialog. `worker::WorkTracker` plus the
//! watchdog abandon a generation past `config::config::engine_give_up` (default 60 s,
//! clamped 1..=3600): `worker::WORKER_GENERATION` advances, `engines::end_owned_office` ends
//! the owned processes, and the next request starts a fresh worker. Nothing on the hover path
//! waits on that thread; only `worker::shutdown` waits a bounded `worker::SHUTDOWN_GRACE` (4 s)
//! before detaching it.
//!
//! UNIT: Office's export calls take a file name, not a stream. One render writes one
//! `renderers::RenderTarget` file (`page-<pid>-<counter>.<ext>`) under
//! `document_cache::temp_folder()`, which `renderers::take_render` reads back and deletes
//! (every candidate extension is removed; empty or unreadable bytes count as no render).
//! Kept pages live in `document_cache`, bounded by `document_cache_mb` and keyed by
//! lowercased path + engine name (`config::config::OfficeEngine::MicrosoftOffice`) + len + mtime.
//! State kept in this module: `worker::REQUEST`, `worker::WHOLE_REQUESTS`/`WHOLE_ACTIVE`, the
//! 64-entry in-memory `worker::FAILURES` refusal cache (`worker::FAILURE_BACKOFF` = 120 s),
//! the live `engines::Engines` instances, and `worker::WORKER_GENERATION`; whole-document
//! refusals are marked in `document_cache` under the `-full` key instead.

mod com;
mod engines;
mod renderers;
mod worker;

pub(crate) use worker::{
    enabled, held_page, held_whole_page, hover_ended, page_is_narrower_than,
    page_is_workbook_picture, request, request_whole, shutdown, stop_engines, wake, whole_refused,
    whole_supported,
};

/// Re-exported at the tier root so refusal memoization is on the tier's own surface rather
/// than only in `worker`; currently unused outside it (`#[allow(unused_imports)]`) — the
/// worker's own `Refused` branch is the only caller.
#[allow(unused_imports)]
pub(crate) use worker::remember_failure;

// Test-only imports for `mod tests` (`use super::*`), grouped per submodule this file is split
// across: `com`, `engines`, `renderers`, `worker`.
#[cfg(test)]
use com::{last_failure, path_variant, Object};
#[cfg(test)]
use engines::{the_engine_is_idle, Engine, Engines};
#[cfg(test)]
use renderers::{alerts_off, has_zone_identifier, with_a_workbook, MAX_SLIDE_EXPORT_WIDTH};
#[cfg(test)]
use worker::{render_request, RenderOutcome, RenderRequest, WORKER_GENERATION};

#[cfg(test)]
use crate::app::engine_processes;
#[cfg(test)]
use crate::config::config::OfficeEngine;
#[cfg(test)]
use crate::engines::document_cache::{self, PageKind};
#[cfg(test)]
use crate::formats::office_formats::{app_for, container_kind, OfficeApp};
#[cfg(test)]
use std::path::{Path, PathBuf};
#[cfg(test)]
use std::sync::atomic::Ordering;
#[cfg(test)]
use std::time::{Duration, Instant};
#[cfg(test)]
use windows::core::VARIANT;
#[cfg(test)]
use windows::Win32::System::Com::{CoInitializeEx, COINIT_APARTMENTTHREADED};

#[cfg(test)]
mod tests;

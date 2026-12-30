//! Shell-object lifecycle and loop-scoped memo state for `views::ItemResolver` (its only `impl`
//! block): UI Automation client creation/rebind, Shell `IShellWindows` collection, per-frame view
//! set, item/probe memos, view anchor; plus `SuppressedHover` and `KeyboardPointerPause` (state
//! machines held by `hook_session::HookSession`).
//!
//! WHY the resolver owns the COM proxies: they are Explorer's own objects and fail permanently
//! once that process is gone, so `rebuild_shell` drops them on restart
//! (`src/shell/explorer_hook/main_loop.rs::run_explorer_hook`); walks read them through
//! `&mut ItemResolver` rather than keeping their own.

use super::*;

impl ItemResolver {
    pub(super) fn new(automation: Option<AutomationClient>) -> Self {
        let item_index_property = register_item_index_property();
        let automation_bounded = automation.as_ref().is_some_and(|client| client.bounded);

        let mut resolver = Self {
            automation: automation.map(|client| client.client),
            automation_bounded,
            cache: None,
            walker: None,
            item_index_property,
            shell_windows: None,
            window_views: None,
            item: None,
            probe: None,
            dialog_folder: None,
            pane_folder: None,
            other_manager_folder: None,
            list_view: None,
        };
        resolver.rebuild_automation_parts();
        resolver.rebuild_shell();
        resolver
    }

    /// Build the batched cache request and tree walker from `self.automation`.
    /// INVARIANT: called whenever the client is replaced (`new`, `rebuild_automation`), so no
    /// cache or walker built from one client is read through its successor.
    fn rebuild_automation_parts(&mut self) {
        let (cache, walker) = match self.automation.as_ref() {
            Some(automation) => unsafe {
                let cache = automation.CreateCacheRequest().ok();
                if let Some(cache) = cache.as_ref() {
                    let _ = cache.SetTreeScope(TreeScope_Element);
                    for property in [
                        UIA_ControlTypePropertyId,
                        UIA_BoundingRectanglePropertyId,
                        UIA_NativeWindowHandlePropertyId,
                        UIA_NamePropertyId,
                        // Two extra cached properties beside the four every element carries
                        // (ControlType/BoundingRectangle/NativeWindowHandle/Name):
                        // - FullDescription: folder stated by a GPU-drawn window's address group
                        //   (rustyfiles' omnibar); read by `ui_elements::element_description`.
                        // - AriaRole: AccessKit maps `Role::ListBox` and `Role::List` to one UIA
                        //   List control type; role "listbox" tells a file list from the sidebar
                        //   (`ui_elements::element_aria_role`, used by `other_manager`).
                        UIA_FullDescriptionPropertyId,
                        UIA_AriaRolePropertyId,
                    ] {
                        let _ = cache.AddProperty(property);
                    }
                    if let Some(item_index) = self.item_index_property {
                        let _ = cache.AddProperty(item_index);
                    }
                    let _ = cache.AddPattern(UIA_LegacyIAccessiblePatternId);
                    // Value pattern: how an AccessKit text input exposes its text (AccessKit
                    // has no LegacyIAccessible pattern, so `element_value` answers nothing).
                    // Cached so `ui_elements::element_edit_text` reads an edit field's path
                    // from the cache rather than a crossing per element (`other_manager`).
                    let _ = cache.AddPattern(UIA_ValuePatternId);
                }
                (cache, automation.ControlViewWalker().ok())
            },
            None => (None, None),
        };

        self.cache = cache;
        self.walker = walker;
    }

    /// Rebind the UI Automation client when it is missing or unbounded.
    /// CONTRACT: no-op while `automation_bounded`; otherwise asks `automation_client()`.
    /// - No client yet: installs whatever came back, even unbounded — without this a client
    ///   that failed once is never retried and every hover for the rest of the run answers nothing.
    /// - Unbounded client held: replaces it only with a bounded client (same-kind replacement
    ///   would discard the cache/walker for nothing).
    /// - Callers retry while `!automation_bounded` from `UIA_REBIND_RETRY_MS`, doubling up to
    ///   `UIA_REBIND_INTERVAL_MAX_MS`
    ///   (`src/shell/explorer_hook/main_loop.rs::run_explorer_hook`).
    ///
    /// GOTCHA: `CUIAutomation8`/`IUIAutomation2` is the in-process UIA object, not a shell
    /// dependency, so a machine without it never upgrades; the unbounded legacy client is kept.
    /// Timeouts cannot be attached to a client without `IUIAutomation2`, and no user-mode code can
    /// interrupt a probe already inside one.
    pub(super) fn rebuild_automation(&mut self) {
        if self.automation_bounded {
            return;
        }

        let Some(client) = automation_client() else {
            return;
        };

        if !client.bounded && self.automation.is_some() {
            return;
        }

        self.automation = Some(client.client);
        self.automation_bounded = client.bounded;
        self.rebuild_automation_parts();
    }

    /// Rebuild the Shell window collection and drop everything read through the old one:
    /// `window_views`, `item`, `dialog_folder`, `pane_folder`, `other_manager_folder`.
    /// WHY: those are Explorer COM proxies or values read through its views; after Explorer
    /// restarts they point into a dead process and fail permanently.
    /// NOT dropped here: `probe` is cleared per tick by `forget_probe`; `list_view` is replaced
    /// when a different list HWND is read (`list_view::the_reads_of`).
    /// CALLERS: `src/shell/explorer_hook/main_loop.rs::run_explorer_hook` on
    /// `explorer_restart_count()` change or while `shell_windows` stays `None` past
    /// `SHELL_COLLECTION_RETRY_MS`; `src/shell/explorer_hook/tests/display.rs`.
    pub(super) fn rebuild_shell(&mut self) {
        self.shell_windows =
            unsafe { CoCreateInstance::<_, IShellWindows>(&ShellWindows, None, CLSCTX_ALL).ok() };
        self.window_views = None;
        self.item = None;
        self.dialog_folder = None;
        self.pane_folder = None;
        self.other_manager_folder = None;
    }

    /// Drop the cached view set (`window_views`) plus the folder memos (`forget_dialog_folder`).
    /// CONTRACT: for callers that saw a place change the set cannot detect — a set is kept across
    /// navigation because the same view object reads its new folder (`shell_views::frame_views`);
    /// cost is one view walk on the next probe.
    /// CALLERS: `src/shell/explorer_hook/main_loop.rs` display-layout change,
    /// `src/shell/explorer_hook/pin_watch.rs` click/retry, `shell_views::item_file_path` on a
    /// stale/unclaimed set.
    pub(super) fn forget_window_views(&mut self) {
        self.window_views = None;
        self.forget_dialog_folder();
    }

    /// Drop the three "folder a listing is showing" memos: `dialog_folder`
    /// (`file_dialog::dialog_folder`), `pane_folder` (`q_dir::pane_folder`),
    /// `other_manager_folder` (`other_manager::folder_candidates`).
    /// WHY with the view set: a place change invalidates every answer read against the place left;
    /// each memo also expires on its own `FOLDER_PROBE_MS` TTL.
    pub(super) fn forget_dialog_folder(&mut self) {
        self.dialog_folder = None;
        self.pane_folder = None;
        self.other_manager_folder = None;
    }

    /// Anchor index (into `window_views.views`) the pointer was last inside for `frame`; `None`
    /// when no set is kept for `frame` or none was recorded.
    /// Used by `locations::anchored_view_context` when the pointer is inside none of the frame's
    /// views (navigation pane, toolbar, details pane): answers with the tab last worked in
    /// instead of an arbitrary view (`views::WindowViews::anchor`).
    pub(super) fn remembered_view(&self, frame: isize) -> Option<usize> {
        self.window_views
            .as_ref()
            .filter(|set| set.frame == frame)
            .and_then(|set| set.anchor)
    }

    /// Record `index` as `window_views.anchor` when the kept set is for `frame`; no-op otherwise.
    pub(super) fn remember_view(&mut self, frame: isize, index: usize) {
        if let Some(set) = self.window_views.as_mut() {
            if set.frame == frame {
                set.anchor = Some(index);
            }
        }
    }

    /// Drop the item memo (`views::AnsweredItem`).
    /// Called for every event that makes the item under a parked pointer a new question: wheel
    /// scroll, navigation/activation key, a press that may sort the view, display/place reset,
    /// click, or a view-set re-read. `item_under` otherwise keeps the answer while the pointer
    /// stays in the same box of the same window.
    pub(super) fn forget_item(&mut self) {
        self.item = None;
    }

    /// Drop the per-tick probe memo (`views::ProbeMemo`); called at the top of every loop tick
    /// so an answer is never carried into the next tick (`main_loop::run_explorer_hook`).
    pub(super) fn forget_probe(&mut self) {
        self.probe = None;
    }

    /// `Some(answer)` when `point` was already probed this tick (inner `None` = probed, no file);
    /// `None` when `point` differs from the memo.
    pub(super) fn probed_at(&self, point: POINT) -> Option<Option<PathBuf>> {
        self.probe
            .as_ref()
            .filter(|probe| probe.point.x == point.x && probe.point.y == point.y)
            .map(|probe| probe.answer.clone())
    }

    /// Replace the probe memo with `point` -> `answer` (one point kept per tick).
    pub(super) fn remember_probe(&mut self, point: POINT, answer: Option<PathBuf>) {
        self.probe = Some(ProbeMemo { point, answer });
    }

    /// Cached answer for the item under `point` in window `drawn_in`: `Some(path)` while the
    /// pointer is inside the remembered box of the same window (`views::AnsweredItem`),
    /// `Some(None)` for a remembered item with no previewable file, `None` when no memo matches.
    /// UNIT: `bounds` is `(left, top, right, bottom)` with exclusive right/bottom
    /// (`locations::point_in_box`).
    pub(super) fn item_under(&self, point: POINT, drawn_in: isize) -> Option<Option<PathBuf>> {
        self.item
            .as_ref()
            .filter(|answered| {
                answered.drawn_in == drawn_in && point_in_box(point, answered.bounds)
            })
            .map(|answered| answered.path.clone())
    }

    /// Store `look`'s item box, window and path as the item memo; a look with no `item_bounds`
    /// stores nothing — a failed ask is re-asked next tick
    /// (`probe_trace::read_failure_is_the_same_item`).
    pub(super) fn remember_item(&mut self, look: &PointerLook) {
        self.item = look.item_bounds.map(|bounds| AnsweredItem {
            drawn_in: look.drawn_in,
            bounds,
            path: look.path.clone(),
        });
    }
}

/// UI Automation connection and transaction timeout; passed to both `IUIAutomation2` setters.
/// UNIT: milliseconds.
/// WHY: every probe crosses into Explorer's thread; without a timeout a hung shell would hold
/// this thread inside a probe indefinitely — loop backoffs only run between ticks and cannot
/// interrupt a call in flight (`src/shell/explorer_hook/hook_session.rs::HookSession`).
pub(super) const UIA_TIMEOUT_MS: u32 = 500;

/// First retry wait before `ItemResolver::rebuild_automation` is asked again, and the ceiling the
/// per-ask doubling reaches.
/// UNIT: milliseconds.
/// CALLERS: `src/shell/explorer_hook/main_loop.rs::run_explorer_hook` polls while
/// `!resolver.automation_bounded`; a bounded client stops the asks.
pub(super) const UIA_REBIND_RETRY_MS: u64 = 2000;
pub(super) const UIA_REBIND_INTERVAL_MAX_MS: u64 = 60_000;

/// UI Automation client shared by pointer and keyboard item resolution, plus whether its calls
/// are bounded by timeouts.
pub(super) struct AutomationClient {
    client: IUIAutomation,
    /// True iff the `IUIAutomation2` cast succeeded AND both timeout setters returned `Ok`.
    /// Carried beside the client (not assumed from it): `ItemResolver::rebuild_automation`
    /// retries while false, and an unbounded client costs a probe that waits for the shell
    /// however long it takes.
    bounded: bool,
}

/// Create the UI Automation client: `CUIAutomation8` (supports `IUIAutomation2`, where the
/// timeouts live), falling back to legacy `CUIAutomation` when creation fails.
///
/// CONTRACT: returns `Some` even when the client cannot be bounded — an unbounded client still
/// resolves items (the pre-timeout behaviour); failing here left every hover without a preview.
/// `bounded` is true only if the `IUIAutomation2` cast succeeds and BOTH
/// `SetConnectionTimeout` and `SetTransactionTimeout` accept `UIA_TIMEOUT_MS` (a client that
/// answered the interface but refused a setter is unbounded, not bounded).
/// WHY retry is sound: the fallback is taken whenever `CUIAutomation8` cannot be created
/// (including a shell not yet up), so an unbounded result is not settled — callers re-ask via
/// `ItemResolver::rebuild_automation`.
pub(super) fn automation_client() -> Option<AutomationClient> {
    let client: IUIAutomation = unsafe {
        match CoCreateInstance(&CUIAutomation8, None, CLSCTX_ALL) {
            Ok(client) => client,
            Err(_) => CoCreateInstance(&CUIAutomation, None, CLSCTX_ALL).ok()?,
        }
    };

    let bounded = match client.cast::<IUIAutomation2>() {
        Ok(bounded) => unsafe {
            bounded.SetConnectionTimeout(UIA_TIMEOUT_MS).is_ok()
                && bounded.SetTransactionTimeout(UIA_TIMEOUT_MS).is_ok()
        },
        Err(_) => false,
    };

    Some(AutomationClient { client, bounded })
}

/// Register Explorer's `ItemIndex` UIA property and return its runtime property id.
///
/// WHY: the id a registered property is read under is assigned at runtime, so the published
/// `ItemIndex_Property_GUID` must be exchanged for it once via `CUIAutomationRegistrar`.
/// CONTRACT: `None` if the registrar cannot be created, refuses the property, or answers id 0;
/// then `HoveredItem::index` is always `None` (`ui_elements::element_item_index`), so the
/// position-based Shell branch of `shell_views::item_file_path` yields nothing and pointer /
/// keyboard fall back to `HoveredItem::value`/name text (`shell_views::resolve_file_under_cursor`,
/// `focus_items::resolve_focused_item_to_path`).
pub(super) fn register_item_index_property() -> Option<UIA_PROPERTY_ID> {
    unsafe {
        let registrar: IUIAutomationRegistrar =
            CoCreateInstance(&CUIAutomationRegistrar, None, CLSCTX_INPROC_SERVER).ok()?;
        let property = registrar
            .RegisterProperty(&UIAutomationPropertyInfo {
                guid: ItemIndex_Property_GUID,
                pProgrammaticName: w!("ItemIndex"),
                r#type: UIAutomationType_Int,
            })
            .ok()?;

        (property > 0).then_some(UIA_PROPERTY_ID(property))
    }
}

/// "Do not preview this file" latch: a delay, not a verdict.
/// CONTRACT: `file` is held off the stationary mouse hover path until
/// `rehover_allowed(hover_delay_ms.max(same_file_rehover_delay_ms))` passes
/// (`main_loop::run_explorer_hook`), and a moved tick that resolves another file clears it
/// immediately. Keyboard previews dismissed by a mouse move, an activation key, or a
/// preview-hover dismissal latch their file the same way (`hook_session::HookSession`), so the
/// handover cannot flash the file back while a pointer parked on it previews after the delay.
#[derive(Default)]
pub(super) struct SuppressedHover {
    pub(super) file: Option<PathBuf>,
    started_at: Option<Instant>,
}

impl SuppressedHover {
    pub(super) fn clear(&mut self) {
        self.file = None;
        self.started_at = None;
    }

    pub(super) fn suppress(&mut self, file: PathBuf) {
        self.file = Some(file);
        self.started_at = Some(Instant::now());
    }

    pub(super) fn matches(&self, path: &Path) -> bool {
        self.file
            .as_ref()
            .map(|file| same_path(file, path))
            .unwrap_or(false)
    }

    pub(super) fn rehover_allowed(&self, required_delay_ms: u64) -> bool {
        self.started_at
            .map(|started| started.elapsed() >= Duration::from_millis(required_delay_ms))
            .unwrap_or(true)
    }
}

/// Pointer freeze for keyboard previews: a keyboard preview placed beside the focused item can
/// land over the parked cursor, and the pointer must not take over in that case.
/// INVARIANT: `armed` is decided from the preview's on-screen box (`evaluate_box`), never at spawn
/// time — the box is known only once the preview thread publishes it (`preview_screen_rect`);
/// `freezes_pointer()` is true while `armed` or while the box watch is pending.
/// Released only by `clear()` (mouse move past `move_threshold_px`, wheel/mouse press handing
/// control to the mouse, or a session reset), so cursor jitter cannot end a keyboard preview.
#[derive(Default)]
pub(super) struct KeyboardPointerPause {
    armed: bool,
    /// Deadline for the box watch, set by `watch_for_box` on every keyboard preview spawn; `Some`
    /// while waiting for a stable `preview_screen_rect()`, cleared once the box is decided or the
    /// deadline (now + `KEYBOARD_PREVIEW_BOX_WATCH_MS`) passes.
    box_watch_until: Option<Instant>,
    /// Previous observed box; `evaluate_box` requires two consecutive equal observations before
    /// trusting it (a preview being replaced can still report the outgoing window).
    last_box: Option<(i32, i32, i32, i32)>,
}

impl KeyboardPointerPause {
    /// Arm the box watch for one keyboard preview spawn (`KEYBOARD_PREVIEW_BOX_WATCH_MS`):
    /// disarms the freeze, drops the previous box, and waits for `evaluate_box` to decide from
    /// the published `preview_screen_rect()`.
    pub(super) fn watch_for_box(&mut self) {
        self.armed = false;
        self.last_box = None;
        self.box_watch_until =
            Some(Instant::now() + Duration::from_millis(KEYBOARD_PREVIEW_BOX_WATCH_MS));
    }

    pub(super) fn clear(&mut self) {
        self.armed = false;
        self.box_watch_until = None;
        self.last_box = None;
    }

    /// Whether a box watch is pending (`evaluate_box` should be fed the current box each tick).
    pub(super) fn is_watching(&self) -> bool {
        self.box_watch_until.is_some()
    }

    /// True while the pointer must not drive, probe or dismiss previews: the preview box is
    /// either known to cover the cursor (`armed`), or still being waited on.
    pub(super) fn freezes_pointer(&self) -> bool {
        self.armed || self.box_watch_until.is_some()
    }

    /// Mouse-takeover movement threshold: `KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS` while
    /// `keyboard_owns_screen` or `freezes_pointer()`, else `MOUSE_MOVE_PIXELS`; the wider
    /// tolerance holds for the whole keyboard turn, not only while the box covers the cursor.
    /// UNIT: logical pixels scaled by `dpi / 96.0`, rounded to `i32`.
    pub(super) fn move_threshold_px(&self, keyboard_owns_screen: bool, dpi: u32) -> i32 {
        let logical_pixels = if keyboard_owns_screen || self.freezes_pointer() {
            KEYBOARD_POINTER_MOVE_TOLERANCE_PIXELS
        } else {
            MOUSE_MOVE_PIXELS
        };

        (logical_pixels * dpi as f32 / 96.0).round() as i32
    }

    /// Decide `armed` from the preview's on-screen box (`preview_screen_rect()` in `main_loop`).
    /// INVARIANT: `armed` is set only after the same `Some(box)` is observed twice in a row — a
    /// preview being replaced can still report the outgoing window; a first/different box is
    /// stored and waits. `None` clears `last_box` and keeps waiting until the watch deadline
    /// expires, so a preview that never appears cannot freeze the pointer forever.
    /// UNIT: `box` is `(left, top, right, bottom)`; `armed` uses half-open edges (`x < right`,
    /// `y < bottom`).
    pub(super) fn evaluate_box(
        &mut self,
        cursor: POINT,
        preview_box: Option<(i32, i32, i32, i32)>,
    ) {
        let Some(watch_until) = self.box_watch_until else {
            return;
        };

        let Some(box_rect) = preview_box else {
            self.last_box = None;
            if Instant::now() >= watch_until {
                self.box_watch_until = None;
            }
            return;
        };

        if self.last_box != Some(box_rect) {
            self.last_box = Some(box_rect);
            return;
        }

        let (left, top, right, bottom) = box_rect;
        self.box_watch_until = None;
        self.last_box = None;
        self.armed = cursor.x >= left && cursor.x < right && cursor.y >= top && cursor.y < bottom;
    }
}

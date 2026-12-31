//! 3D model previews via an installed f3d (`f3d.exe`).
//!
//! A model (mesh, CAD exchange, point cloud, dataset) is a scene, not a frame a decoder can
//! produce; this app ships no renderer. f3d renders it into a window this app shows.
//!
//! Claim path: `lists::F3D` (default `DEFAULT_F3D_EXTENSIONS`, defined in
//! `src/formats/lists/built_ins.rs`: f3d 4.0.1 reader names minus names other app lists claim,
//! `dxf` kept shared, single-char `e`/`g`/`x` dropped, lowercased/deduped/sorted) and
//! `model_formats::claims_content` (front/body check). `claims_content` returns true for
//! user-added/unknown names, the four names with no inspectable front (`sbet`, `qi`, `splat`,
//! `xbf`), and unreadable non-DXF heads; a DXF body is always scanned.
//! `dxf` is shared with `[libre]`: `src/formats/model_formats/dxf.rs::is_3d` scans the body;
//! 3D goes to f3d only when an install and the Models gate are present
//! (`src/formats/routing.rs::claim_libre`), otherwise the 2D render engine claims it.
//!
//! `refused` is always `false`: `model_formats` has already filtered, so f3d refusals are never
//! recorded here.
//!
//! `launch_args` owns the entire f3d command line and is pure so flag regressions are testable
//! without a desktop. Process launch, window wait, frame strip and styling belong to
//! `src/ui/preview_window/f3d_player.rs`, beside this app's mpv and ffplay players.

use crate::config::config::{AppConfig, TransparentBackground};
use crate::formats::codecs;
use once_cell::sync::Lazy;
use std::ffi::{OsStr, OsString};
use std::path::{Path, PathBuf};
use std::sync::Mutex;

/// Executable name `f3d.exe`; also the player image name recorded and verified by
/// `src/ui/preview_window/ffplay_window.rs` beside `ffplay.exe` and `mpv.exe`.
pub const F3D_NAME: &str = "f3d.exe";

/// Nominal model preview box `1280x800` (pixels): a scene has no intrinsic size, so f3d is asked
/// for this box scaled by the `model_scale` share (see
/// `src/ui/preview_window/preview_scale.rs::scale_of_kind`).
pub const MODEL_WIDTH: u32 = 1280;
pub const MODEL_HEIGHT: u32 = 800;

/// Nominal model preview box `(MODEL_WIDTH, MODEL_HEIGHT)`. `src/ui/preview_window/dimensions.rs`
/// returns it for `PreviewType::Models` only where f3d is available.
pub fn model_box() -> (u32, u32) {
    (MODEL_WIDTH, MODEL_HEIGHT)
}

/// f3d `background-color` value for a model: the app's picture backdrop (`Backdrop::Image`,
/// which `src/formats/routing.rs::backdrop_of` assigns to `PreviewType::Models`).
///
/// GOTCHA: f3d paints one flat colour. `Checkerboard` uses its darker square; `Transparent`
/// uses the same grey because f3d has no squares and no desktop see-through.
pub fn background_argument(backdrop: TransparentBackground) -> String {
    // 0.565 = 144/255 rounded to 3 decimals; dark square of
    // src/ui/preview_window/pixels.rs::checkerboard_color.
    let value = match backdrop {
        TransparentBackground::White => "1.000,1.000,1.000",
        TransparentBackground::Black => "0.000,0.000,0.000",
        TransparentBackground::Checkerboard | TransparentBackground::Transparent => {
            "0.565,0.565,0.565"
        }
    };

    value.to_string()
}

/// Full f3d command line for a launch.
///
/// GOTCHA: stock config is kept; overlays are disabled one switch at a time. `--no-config`
/// (f3d 4.0.1) is not used: it also drops per-format configs such as `10_native.json` (STL
/// up-axis/camera). Measured on 4.0.1: these switches match the stock render with axis, grid
/// and filename hidden.
///
/// `-D option=value` is one argv entry; unknown options are warned and ignored; names are the
/// config-file flat names (`filename`, not `ui.filename`). Three window-furniture options use
/// the `ui.` prefix (`ui.console`, `ui.cheatsheet`, `ui.drop_zone.enable`).
///
/// `--position` is the decorated window origin and `--resolution` its client size (verified on
/// 4.0.1). The frame is stripped after launch (`src/ui/preview_window/f3d_player.rs`); the
/// window starts parked off every display (`f3d_player::the_parking_origin`) and moves to the box
/// in `f3d_player::show_the_window` -> `place_the_window` (`note_the_box` only records `(w, h)`).
/// CONTRACT: only `box_.2` and
/// `box_.3` are read, as `(width, height)` clamped to >= 1 (`box_.0`/`box_.1` ignored);
/// `position` supplies `--position`; path is the last argv. GOTCHA: `f3d_player.rs::launch`
/// forwards its `ScreenRegion` `(left, top, right, bottom)` here, so production currently
/// passes right/bottom as width/height; tests pass `(l, t, w, h)`.
///
/// `ambient-occlusion=true` is the only effect added (stock leaves it off): untextured grey
/// meshes (every `.stl`, most CAD) rendered as near-flat silhouettes (measured luminance
/// variation ~7/255); screen-space contact shading restores depth without changing file
/// colours. Tone mapping and anti-aliasing are deliberately inherited from stock config (see
/// `tests::the_launch_asks_for_depth_as_well_as_the_box`).
///
/// `loading-progress=true` requests f3d's stdout loading line (`100%` marker), which the host's
/// show gate waits on; reading pixels instead sees the backdrop until the scene is drawn (see
/// `src/ui/preview_window/f3d_load.rs` and `pin_film_thumbnail::the_source_drew`).
pub fn launch_args(
    path: &Path,
    box_: (i32, i32, i32, i32),
    position: (i32, i32),
    background: &str,
) -> Vec<OsString> {
    let (_, _, width, height) = box_;
    let (x, y) = position;
    let mut args: Vec<OsString> = vec![
        "--resolution".into(),
        format!("{},{}", width.max(1), height.max(1)).into(),
        "--position".into(),
        format!("{},{}", x, y).into(),
        "--multi-file-mode".into(),
        "single".into(),
    ];

    for option in [
        "ui.console=false",
        "ui.cheatsheet=false",
        "ui.drop_zone.enable=false",
        "axis=false",
        "grid=false",
        "filename=false",
        "hdri-filename=false",
        "notifications=false",
        // 100% line is written/flushed to stdout ~150-200 ms on 4.0.1 and gates the host's
        // show (see src/ui/preview_window/f3d_load.rs).
        "loading-progress=true",
        "animation-progress=none",
        // The one effect added rather than inherited from stock config (see `launch_args`).
        "ambient-occlusion=true",
    ] {
        args.push("-D".into());
        args.push(option.into());
    }

    args.push("-D".into());
    args.push(format!("background-color={background}").into());
    args.push(path.as_os_str().to_os_string());
    args
}

/// Installer's subfolder under `%ProgramFiles%` (`f3d\bin`).
const INSTALL_FOLDER: &str = r"f3d\bin";

/// Whether an f3d install resolves (`program().is_some()`): chosen file, PATH hit, or installer
/// folder.
/// GOTCHA: `program()` locks `crate::CONFIG`; do not call while holding it (use
/// `available_in(config)`).
pub fn available() -> bool {
    program().is_some()
}

/// `available()` for a caller already holding `&AppConfig`.
///
/// WHY: routing claims run with the `CONFIG` lock held (`src/ui/preview_window/hover_facts.rs`
/// -> `routing::resolve` -> `claim_models`/`claim_libre`/`readers_for`); `program()` locks
/// `CONFIG`, so `available()` there would deadlock on the non-reentrant `std::sync::Mutex`.
/// The chosen path comes from the caller's config; `INSTALLATIONS` supplies the machine half.
pub fn available_in(config: &AppConfig) -> bool {
    let (on_path, installed) = installations();

    resolve(Some(Path::new(&config.f3d_path)), on_path, installed).is_some()
}

/// Whether f3d has already refused `path`; always `false`.
///
/// WHY: f3d 4.0.1 was measured to open every extension it lists; the list plus
/// `model_formats::claims_content` is the whole filter, so a name outside the list is never
/// launched and a file reaching here is not one the engine refuses.
pub fn refused(_path: &Path) -> bool {
    false
}

/// The `f3d.exe` a launch runs: `resolve` over the chosen `config.f3d_path` (while it is a
/// file), the PATH install, then `%ProgramFiles%\f3d\bin\f3d.exe`.
/// CONTRACT: a chosen path that has gone falls back to detection while the setting stays as
/// written, so a portable or custom build still wins once its file exists (see `resolve`).
pub fn program() -> Option<PathBuf> {
    let chosen = crate::CONFIG
        .lock()
        .ok()
        .map(|config| PathBuf::from(&config.f3d_path));

    let (on_path, installed) = installations();

    resolve(chosen.as_deref(), on_path, installed)
}

/// `(find_program hit, %ProgramFiles% installer hit)`; both are existing files or `None`.
type Installs = (Option<PathBuf>, Option<PathBuf>);

/// Machine-level f3d installs, probed once and cached apart from `config.f3d_path`.
/// WHY: these are machine facts, and `available_in` must not take the `CONFIG` lock to ask
/// whether an engine exists at all (see `available_in`).
static INSTALLATIONS: Lazy<Mutex<Option<Installs>>> = Lazy::new(|| Mutex::new(None));

/// Clear the cached machine installs so a newly installed `f3d.exe` resolves.
/// Called via `src/formats/codecs.rs::refresh` on tray menu build, winget completion
/// (`src/app/winget.rs::started`) and config load/reload
/// (`src/config/config/settings_io.rs::reset_engine_choices`). Without it the menu row can
/// record the install while hovers keep using the startup install list.
pub(crate) fn refresh() {
    if let Ok(mut cached) = INSTALLATIONS.lock() {
        *cached = None;
    }
}

fn installations() -> Installs {
    if let Ok(cached) = INSTALLATIONS.lock() {
        if let Some(answer) = cached.as_ref() {
            return answer.clone();
        }
    }

    let answer = (
        // `find_program` checks the app exe folder, then each PATH entry, first file hit;
        // then the installer folder under `%ProgramFiles%` if its f3d.exe exists.
        codecs::find_program(F3D_NAME),
        install_folder(std::env::var_os("ProgramFiles").as_deref())
            .filter(|program| program.is_file()),
    );

    if let Ok(mut cached) = INSTALLATIONS.lock() {
        *cached = Some(answer.clone());
    }

    answer
}

/// Preferred order: chosen path while `is_file`, then PATH hit, then installer hit.
/// CONTRACT: a stale chosen path is not an error; it is skipped and the setting is left
/// untouched for when the file returns.
fn resolve(
    chosen: Option<&Path>,
    on_path: Option<PathBuf>,
    installed: Option<PathBuf>,
) -> Option<PathBuf> {
    chosen
        .filter(|chosen| chosen.is_file())
        .map(Path::to_path_buf)
        .or(on_path)
        .or(installed)
}

/// `%ProgramFiles%\f3d\bin\f3d.exe`; `None` when the `ProgramFiles` env var is unset.
fn install_folder(program_files: Option<&OsStr>) -> Option<PathBuf> {
    Some(
        Path::new(program_files?)
            .join(INSTALL_FOLDER)
            .join(F3D_NAME),
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    /// CONTRACT: `launch_args` emits resolution from `box_`, position from `position`, `single`
    /// multi-file mode, overlay switches off (axis/grid/filename), the backdrop colour,
    /// `loading-progress=true`, never `--no-config`, with the file last.
    /// GOTCHA: this call passes the same `(10, 20)` as box origin and position, so the `10,20`
    /// assertion does not distinguish them; `the_parked_launch_*` below does.
    #[test]
    fn the_launch_asks_for_the_box_and_turns_every_overlay_off() {
        let args = launch_args(
            Path::new("a-model.stl"),
            (10, 20, 640, 480),
            (10, 20),
            "0.5,0.5,0.5",
        );
        let asked: Vec<String> = args
            .iter()
            .map(|arg| arg.to_string_lossy().into_owned())
            .collect();
        let has = |argument: &str| asked.iter().any(|asked| asked == argument);

        assert!(has("640,480"), "the client size asked for: {asked:?}");
        assert!(has("10,20"), "and where the window is asked to be");
        assert!(has("single"), "one file is one scene");
        for overlay in ["axis=false", "grid=false", "filename=false"] {
            assert!(has(overlay), "{overlay} is turned off: {asked:?}");
        }
        assert!(has("background-color=0.5,0.5,0.5"), "the app's backdrop");
        assert!(
            has("loading-progress=true"),
            "the viewer's own loading report is asked for, which is what a host's show is gated \
             on: {asked:?}"
        );
        assert!(
            !has("--no-config"),
            "the per-format camera configs are kept (see `launch_args`)"
        );
        assert_eq!(
            asked.last().map(String::as_str),
            Some("a-model.stl"),
            "the file is last, which is where f3d takes it"
        );
    }

    /// CONTRACT: `--resolution` comes from `box_` (`640,480`), `--position` from the caller's
    /// parking origin (`12345,-400`); the box origin (`10,20`) is never emitted.
    /// WHY: `src/ui/preview_window/f3d_player.rs::the_parking_origin` parks the viewer past the
    /// right edge of every display until this app moves it to the box; launching at the box would
    /// flash the decorated window there first.
    #[test]
    fn the_parked_launch_takes_the_size_from_the_box_and_the_place_from_the_caller() {
        let asked: Vec<String> = launch_args(
            Path::new("a-model.stl"),
            (10, 20, 640, 480),
            (12_345, -400),
            "0",
        )
        .iter()
        .map(|arg| arg.to_string_lossy().into_owned())
        .collect();

        assert!(
            asked.iter().any(|arg| arg == "640,480"),
            "the box's client size is what the viewer renders at: {asked:?}"
        );
        assert!(
            asked.iter().any(|arg| arg == "12345,-400"),
            "and the place is the parking origin it was handed: {asked:?}"
        );
        assert!(
            !asked.iter().any(|arg| arg == "10,20"),
            "the box's own origin is never asked for, which is what keeps f3d's window off the \
             screen: {asked:?}"
        );
    }

    /// CONTRACT: `ambient-occlusion=true` is emitted; stock-set options (`tone-mapping`,
    /// `anti-aliasing`, `light-intensity`) are not repeated (they would drift from stock config).
    #[test]
    fn the_launch_asks_for_depth_as_well_as_the_box() {
        let asked: Vec<String> =
            launch_args(Path::new("a-model.stl"), (0, 0, 640, 480), (0, 0), "0")
                .iter()
                .map(|arg| arg.to_string_lossy().into_owned())
                .collect();

        assert!(
            asked.iter().any(|arg| arg == "ambient-occlusion=true"),
            "contact shading is switched on: {asked:?}"
        );
        for inherited in ["tone-mapping=", "anti-aliasing=", "light-intensity="] {
            assert!(
                !asked.iter().any(|arg| arg.starts_with(inherited)),
                "{inherited} is the stock configuration's to set: {asked:?}"
            );
        }
    }

    /// CONTRACT: `background_argument` maps White/Black to flat values and
    /// Checkerboard/Transparent to the darker checker square `0.565,0.565,0.565`.
    #[test]
    fn the_backdrop_is_the_apps_own_colour() {
        assert_eq!(
            background_argument(TransparentBackground::White),
            "1.000,1.000,1.000"
        );
        assert_eq!(
            background_argument(TransparentBackground::Black),
            "0.000,0.000,0.000"
        );
        assert_eq!(
            background_argument(TransparentBackground::Checkerboard),
            "0.565,0.565,0.565"
        );
        assert_eq!(
            background_argument(TransparentBackground::Transparent),
            background_argument(TransparentBackground::Checkerboard),
            "a viewer has no squares and no desktop to show through"
        );
    }

    /// CONTRACT: `resolve` prefers the chosen file, then PATH, then installer; a gone chosen
    /// path falls through; all three absent returns `None`.
    /// WHY: all three are injected, so the developer machine's PATH/Program Files cannot decide
    /// the expectations.
    #[test]
    fn the_chosen_program_is_the_one_run_and_the_rest_are_what_it_falls_back_to() {
        let chosen = std::env::current_exe().expect("this test's own executable");
        let gone = std::env::temp_dir().join(format!(
            "rust-hover-preview-f3d-that-is-gone-{}",
            std::process::id()
        ));
        let on_path = PathBuf::from("a-path-folder").join(F3D_NAME);
        let installed = PathBuf::from("an-install").join(F3D_NAME);

        assert!(!gone.is_file(), "the chosen path is one that is not there");

        assert_eq!(
            resolve(
                Some(&chosen),
                Some(on_path.clone()),
                Some(installed.clone())
            ),
            Some(chosen.clone()),
            "a chosen path that is still a file is the one to run"
        );
        assert_eq!(
            resolve(Some(&gone), Some(on_path.clone()), Some(installed.clone())),
            Some(on_path.clone()),
            "a chosen path that has gone falls back to the PATH"
        );
        assert_eq!(
            resolve(Some(&gone), None, Some(installed.clone())),
            Some(installed.clone()),
            "and to the installer's folder where the PATH has none"
        );

        // `resolve` is also the availability answer: None only when all three are absent.
        assert_eq!(
            resolve(None, None, None),
            None,
            "a machine with no f3d anywhere has no model preview"
        );
        assert_eq!(
            resolve(Some(&chosen), None, None),
            Some(chosen),
            "a machine whose f3d is the path the user set has one"
        );
        assert!(
            resolve(None, Some(on_path), None).is_some(),
            "and one found on the PATH is one too"
        );
    }

    /// CONTRACT: `install_folder(Some(root)) = root\f3d\bin\f3d.exe`; `None` root -> `None`.
    #[test]
    fn the_install_folder_follows_the_root_it_is_given() {
        assert_eq!(
            install_folder(Some(OsStr::new("a-root"))),
            Some(PathBuf::from("a-root").join(INSTALL_FOLDER).join(F3D_NAME)),
            "the install's own folder is joined onto the environment's root"
        );
        assert_eq!(install_folder(None), None);
    }
}

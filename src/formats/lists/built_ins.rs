//! Built-in extension lists this build ships, plus the older snapshots `repair_older_lists`
//! migrates from.
//!
//! One `DEFAULT_*` constant per row of `src/formats/lists/list_store.rs::LISTS`; `*_BEFORE_*` and
//! `*_WITH_*` constants are entry-set histories for rows marked `repaired`. `repair_older_lists`
//! replaces a sanitized config list whose entry set equals the current default or any `before`
//! snapshot with the joined default (entry-set match, order-insensitive: `same_entries`); any other
//! edit is kept as written.
//!
//! CONTRACT: constants only; rows, section/key names, reading/writing and the repair live in
//! `src/formats/lists/list_store.rs`.

/// Default `[image] extensions`: the still and animated picture formats a hover is expected to
/// meet.
///
/// INVARIANT: master picture bucket only; `xcf` (layered document) and `dcm` (scanner dataset)
/// belong to `[magick]` (`DEFAULT_MAGICK_EXTENSIONS`).
///
/// Read natively by this app's `image` crate readers (PNG, JPEG, BMP, TIFF, TGA, QOI, EXR, GIF,
/// Netpbm family) or by Windows codecs through `src/readers/wic_image.rs` (its `CODEC_EXTENSIONS`):
/// `avci` (AVC still), `avif`, `heic`, `heif` and the `avcs`/`avifs`/`heics`/`heifs`/`hif`
/// spellings, `jxl`, `jxr`, `wdp`, `webp`, `dds`, `dib`/`rle`, `ico`/`icon`/`exif`/`cur`, and the
/// camera raws.
///
/// Animated: `apng` is recognized by its `acTL` chunk, not its name
/// (`src/formats/head.rs::png_is_animated`); `gif`, `png` and `webp` are each still or animated.
/// Sequences are read in `src/ui/preview_window/animated.rs` (`gif` crate for GIF, `image` crate
/// for APNG, libwebp for WebP), `src/readers/heif_sequence.rs` (HEIF/AVIF via Media Foundation,
/// falling back to still WIC) and `src/readers/jxl_image.rs` (`jxl-oxide` for animated JPEG XL).
///
/// Codec fallbacks: missing WebP codec -> bundled libwebp (`src/readers/webp_image.rs`); `dds` ->
/// `src/readers/dds_image.rs` for uncompressed formats and BC4/BC5/BC6H/BC7 (WIC reads BC1/BC2/BC3
/// scaled to the preview size); camera raws -> plain-RGB scanner raws use
/// `src/readers/raw_preview.rs::developed_preview` first, others go to the codec then installed
/// ImageMagick (`src/formats/magick_formats.rs`, `src/formats/routing.rs::chain`), then the
/// embedded preview (`src/readers/raw_preview.rs::preview`); `jxl` stills fall back to ImageMagick.
///
/// Camera raws here (also `RAW_EXTENSIONS` in `src/formats/codecs.rs`, which adds `mdc`): `3fr`,
/// `ari`, `arq`, `arw`, `cr2`, `cr3`, `crw`, `dcr`, `dng`, `erf`, `fff`, `iiq`, `k25`, `kdc`,
/// `mef`, `mos`, `mrw`, `nef`, `nrw`, `orf`, `pef`, `raf`, `raw`, `rw2`, `rwl`, `sr2`, `srf`,
/// `srw`, `x3f`.
///
/// GOTCHA: `ari` is not in `src/readers/wic_image.rs::CODEC_EXTENSIONS`, so it is never handed to
/// WIC.
///
/// `svg`/`svgz` are NOT entries here: browser-drawn, owned by `[vector]` and the `Vector` kind
/// (`DEFAULT_VECTOR_EXTENSIONS`, `src/readers/svg_preview.rs`). A hand-edited `[image]` list that
/// still names `svg` routes to `Vector` by name (`src/formats/routing.rs::claim_images`).
pub const DEFAULT_IMAGE_EXTENSIONS: &str =
    "3fr,apng,ari,arq,arw,avci,avcs,avif,avifs,bmp,cr2,cr3,crw,cur,dcr,dds,dib,dng,erf,exr,\
exif,ff,fff,gif,hdr,heic,heics,heif,heifs,hif,ico,icon,iiq,jfif,jpe,jpeg,jpg,jxl,jxr,k25,kdc,\
mef,mos,mrw,nef,nrw,orf,pam,pbm,pef,pgm,png,pnm,ppm,qoi,raf,raw,rle,rw2,rwl,sr2,srf,srw,\
tga,tif,tiff,wdp,webp,x3f";

/// Snapshot of `[image]` while `svg` and `svgz` were entries (includes `dds`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_IMAGE_EXTENSIONS`, dropping `svg`/`svgz` (now `[vector]`'s); any other edit is kept as
/// written. A hand-edited `[image]` list that still names `svg` routes to `Vector` by name
/// (`src/formats/routing.rs::claim_images`).
pub const IMAGE_EXTENSIONS_WITH_SVG: &str =
    "apng,avif,bmp,dds,exr,ff,gif,hdr,heic,heif,ico,jfif,jpe,jpeg,jpg,jxl,pam,pbm,pgm,png,pnm,ppm,qoi,svg,svgz,tga,tif,tiff,webp";

/// Snapshot of `[image]` from before `dds` was added (still names `svg`/`svgz`; no WIC spellings,
/// raws or `avci`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_IMAGE_EXTENSIONS`; any other edit is kept.
pub const IMAGE_EXTENSIONS_BEFORE_DDS: &str =
    "apng,avif,bmp,exr,ff,gif,hdr,heic,heif,ico,jfif,jpe,jpeg,jpg,jxl,pam,pbm,pgm,png,pnm,ppm,qoi,svg,svgz,tga,tif,tiff,webp";

/// Snapshot of `[image]` from before `avci` was added (`dds` present, `svg`/`svgz` already
/// removed). `avci` is the AVC still in the same ISO-BMFF family as HEVC (`heic`) and AV1 (`avif`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_IMAGE_EXTENSIONS`; any other edit is kept.
pub const IMAGE_EXTENSIONS_BEFORE_AVCI: &str =
    "apng,avif,bmp,dds,exr,ff,gif,hdr,heic,heif,ico,jfif,jpe,jpeg,jpg,jxl,pam,pbm,pgm,png,pnm,ppm,qoi,tga,tif,tiff,webp";

/// Snapshot of `[image]` from before the Windows-codec spellings and camera raws were added: equals
/// `IMAGE_EXTENSIONS_BEFORE_AVCI` plus `avci`. `DEFAULT_IMAGE_EXTENSIONS` adds the camera raws and
/// `avcs`, `avifs`, `cur`, `dib`, `exif`, `heics`, `heifs`, `hif`, `icon`, `jxr`, `rle`, `wdp`.
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_IMAGE_EXTENSIONS`; any other edit is kept.
pub const IMAGE_EXTENSIONS_BEFORE_THE_WIC_SPELLINGS: &str =
    "apng,avci,avif,bmp,dds,exr,ff,gif,hdr,heic,heif,ico,jfif,jpe,jpeg,jpg,jxl,pam,pbm,pgm,png,pnm,ppm,qoi,tga,tif,tiff,webp";

/// Snapshot of `[image]` from before the codec formats `avif`, `heic`, `heif`, `jxl` (and `dds`)
/// were added; still names `svg`/`svgz`.
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_IMAGE_EXTENSIONS`; any other edit is kept.
pub const IMAGE_EXTENSIONS_BEFORE_CODEC_FORMATS: &str =
    "apng,bmp,exr,ff,gif,hdr,ico,jfif,jpe,jpeg,jpg,pam,pbm,pgm,png,pnm,ppm,qoi,svg,svgz,tga,tif,tiff,webp";

/// Snapshot of `[image]` from before `svg`/`svgz` were added.
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with `DEFAULT_IMAGE_EXTENSIONS`
/// (which no longer contains `svg`/`svgz`); any other edit is kept.
pub const IMAGE_EXTENSIONS_BEFORE_SVG: &str =
    "apng,bmp,exr,ff,gif,hdr,ico,jfif,jpe,jpeg,jpg,pam,pbm,pgm,png,pnm,ppm,qoi,tga,tif,tiff,webp";

/// Default `[vector] extensions`: the drawings a hover is expected to meet.
///
/// `svg`/`svgz` (same format, gzipped spelling) are drawn by WebView2 and measured/placed by
/// `src/readers/svg_preview.rs`; `wmf`/`emf` are Windows metafiles replayed by the GDI drawing
/// layer (`src/readers/metafile_image.rs`) and stay sharp at any size; `eps`, `epsi`, `epsf`,
/// `epi`, `ept`, `ept2`, `ept3` are encapsulated PostScript spellings read for the embedded preview
/// picture (`src/readers/eps_image.rs`) — PostScript is never interpreted here, and ImageMagick
/// would need a Ghostscript delegate.
///
/// `src/formats/routing.rs::drawing_of` picks the `Vector` half by name (`Drawing::Svg` vs
/// `Drawing::Replayed`).
pub const DEFAULT_VECTOR_EXTENSIONS: &str = "emf,epi,eps,epsf,epsi,ept,ept2,ept3,svg,svgz,wmf";

/// Snapshot of `[vector]` as first shipped, before `svg`/`svgz` were added.
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_VECTOR_EXTENSIONS`; any other edit is kept.
pub const VECTOR_EXTENSIONS_BEFORE_SVG: &str = "emf,eps,epsi,wmf";

/// Snapshot of `[vector]` from before `epsf`, `epi`, `ept`, `ept2`, `ept3` were added (`svg`/`svgz`
/// present).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_VECTOR_EXTENSIONS`; any other edit is kept.
pub const VECTOR_EXTENSIONS_BEFORE_THE_EPS_SPELLINGS: &str = "emf,eps,epsi,svg,svgz,wmf";

/// Default `[design] extensions`: layered documents and project containers a hover is expected to
/// meet.
///
/// `psd`/`psb` are Photoshop documents read for the merged picture at the end of the file, not the
/// layers (`src/readers/psd_image.rs`). `kra` (Krita), `ora` (OpenRaster), `procreate` and the
/// other zip containers are read for the flattened/preview member the application wrote
/// (`src/readers/project_image.rs`); a container with no readable member shows no preview.
///
/// `ai`: normally a PDF (Illustrator's `Create PDF Compatible File`), claimed first by the
/// PDF/ebook path (`src/readers/pdf_preview.rs::is_pdf_file_in_of`). Saved without compatibility it
/// is PostScript, reaches this kind and is read for the preview picture it carries
/// (`src/readers/eps_image.rs`, called from `src/ui/preview_window/load.rs::load_design_preview`);
/// with none, no preview.
///
/// `cdr` is deliberately NOT here: only the small CorelDRAW file-manager thumbnail (96–256 px)
/// could be read here, worse than no preview. The drawing is `[libre]`'s, drawn by LibreOffice when
/// installed (`DEFAULT_LIBRE_EXTENSIONS`, `src/formats/libre_formats.rs`); without it `.cdr` shows
/// nothing. `cdr` sits in one default list only.
pub const DEFAULT_DESIGN_EXTENSIONS: &str = "ai,fig,kra,ora,procreate,psb,psd,sketch,xd";

/// Snapshot of `[design]` from while `cdr` was an entry.
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_DESIGN_EXTENSIONS`, dropping `cdr`; `[libre]` draws it now (`DEFAULT_LIBRE_EXTENSIONS`,
/// `src/formats/libre_formats.rs`). Any other edit is kept.
pub const DESIGN_EXTENSIONS_WITH_CDR: &str = "ai,cdr,fig,kra,ora,procreate,psb,psd,sketch,xd";

/// Snapshot of `[design]` from before `cdr` and `procreate` were added (after `ai` was added).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_DESIGN_EXTENSIONS`, which adds `procreate` only — `cdr` was later moved to `[libre]`
/// and is not a default design entry. Any other edit is kept.
pub const DESIGN_EXTENSIONS_BEFORE_CDR_AND_PROCREATE: &str = "ai,fig,kra,ora,psb,psd,sketch,xd";

/// Snapshot of `[design]` from before `ai` was added (also predates `procreate`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_DESIGN_EXTENSIONS`, adding `ai` and `procreate`; any other edit is kept.
pub const DESIGN_EXTENSIONS_BEFORE_AI: &str = "fig,kra,ora,psb,psd,sketch,xd";

/// Default `[font] extensions`: the font formats a hover is expected to meet — desktop `otf`,
/// `ttf`, `ttc` and webfont containers `woff`, `woff2`, the same outlines in different wrappers.
///
/// WebView2 draws all five; a face inside `.ttc` cannot be addressed by `@font-face`, so
/// `src/readers/font_preview.rs` writes that face out as a standalone font. This side reads only
/// the `cmap` and `name` tables; the drawing is the engine's (`src/engines/webview_preview.rs`).
///
/// GOTCHA: WebView2's OpenType Sanitizer accepts only OpenType and the two WebFont containers, so
/// any other font name added here cannot work: Type 1 (`pfa`, `pfb`), `dfont`, `fon` and the other
/// collection shape are refused before the font stack sees them. Measured on this app's runtime: a
/// `.ttf` loads and an 11 KB `.fon` beside it is refused by the sanitizer, not the font.
pub const DEFAULT_FONT_EXTENSIONS: &str = "otf,ttc,ttf,woff,woff2";

/// Default `[audio] extensions`: every sound the app has an engine to play, in one list — which
/// engine plays a file is a machine/file answer (`src/readers/audio_track.rs::Player`), not the
/// list's.
///
/// Windows media engine families: `wav`/`wave`, `mp3`, `mp2`/`mpa`, `aac`, `m4a`/`m4b` (AAC/ALAC in
/// MP4), `wma`, `flac`, `amr`, `aif`/`aifc`/`aiff`; with the Store media extension also
/// `oga`/`ogg`/`opus`.
///
/// FFmpeg-only families: `ac3`, `ape`, `au`, `awb`, `caf`, `dff`, `dsf`, `dts`, `dtshd`, `eac3`,
/// `mka`, `mpc`, `ofr`, `ofs`, `ra`, `shn`, `snd`, `spx`, `tak`, `tta`, `voc`, `wv`.
///
/// A name whose decoders are on neither engine shows nothing; this list holds only names that play.
pub const DEFAULT_AUDIO_EXTENSIONS: &str = "aac,ac3,aif,aifc,aiff,amr,ape,au,awb,caf,dff,dsf,dts,dtshd,eac3,flac,m4a,m4b,mka,mp2,mp3,mpa,mpc,oga,ogg,ofr,ofs,opus,ra,shn,snd,spx,tak,tta,voc,wav,wave,wma,wv";

/// Default `[video] extensions`: containers and streams the Windows media engine may be asked to
/// play; equals the two `[video]` rows of `README.md` (`Supported Formats → Videos`).
///
/// This list is the name gate for the Native route only:
/// `src/ui/preview_window/video_hw.rs::named_in_the_video_list` requires the name here before
/// `video_player::plays` asks the engine whether the machine can decode the file
/// (`src/readers/video_player/playback.rs::plays`, cached per path+version in `PLAYABLE`). A
/// `[ffmpeg]` name is never handed to the native engine.
///
/// Engine selection (`src/config/config/setting_types.rs::VideoEngine`, default `Best`): mpv if
/// installed; otherwise the Hybrid size rule — Native for a film at or below
/// `VIDEO_FFMPEG_ABOVE_PIXELS`, FFmpeg for larger or unmeasured; explicit choices and the fallback
/// switch are resolved by `src/ui/preview_window/video_hw.rs::resolve_video_engine`.
///
/// Native playback uses this app's own window (pinned frames are resized/maximized/dragged;
/// transport is a real control); FFmpeg (`ffplay`) and mpv use their own windows.
///
/// GOTCHA: a name here does not guarantee the machine decodes every file of that name (e.g. HEVC
/// `.mkv` without the codec, ProRes `.mp4`): `video_player::plays` asks the engine once per
/// path+version, and a refusal means no preview.
pub const DEFAULT_VIDEO_EXTENSIONS: &str = "3g2,3gp,3gpp,asf,avi,dvr-ms,m1v,m2t,m2ts,m2v,m4v,mkv,\
mov,mp4,mpe,mpeg,mpg,mts,qt,ts,vob,webm,wmv";

/// Default `[ffmpeg] extensions`: FFmpeg-only video names — everything the pre-split list held that
/// the native engine must not be asked about; equals the `[ffmpeg]` row of `README.md`
/// (`Supported Formats → Videos`).
///
/// A name here is never passed to the media engine (`video_hw::named_in_the_video_list` checks
/// `[video]` first). Under the default `Best`/`Hybrid` or the `Ffmpeg`/`Mpv` choices it plays
/// through ffplay or mpv wherever installed, whichever list the name is in
/// (`VideoRoute::Ffplay`/`Mpv`); an explicit `Native` with fallback off yields `NoPreview`. On a
/// machine with neither player, the name has no preview at all (`VideoRoute::NoPreview`) rather
/// than a launch that answers nothing (`src/ui/preview_window/video_hw.rs::video_route`).
///
/// Moving a name from here to `[video]` lets the media engine be asked about it instead; cost:
/// where the engine cannot open it and FFmpeg/mpv are absent, there is no preview
/// (`video_player::plays` is the remaining gate).
pub const DEFAULT_FFMPEG_EXTENSIONS: &str =
    "264,265,266,apv,av1,avc,avs,avs2,avs3,bik,bk2,c93,cavs,cdg,cdxl,cin,cpk,dav,\
dif,divx,drc,dv,evc,f4v,flm,flv,gxf,h261,h263,h264,h265,h266,h26l,hevc,ifv,imx,ismv,ivf,ivr,\
kux,m2p,mj2,mjpeg,mjpg,mk3d,moflex,mpv,mve,mvi,mxf,mxg,nsv,nut,obu,ogm,ogv,pmp,psp,rcv,rm,rmvb,\
roq,rsd,smk,str,swf,thp,tod,tp,tr,ty,ty+,usm,vc1,vc2,viv,vro,vvc,vw,wtv,xl,xmv,y4m,yop";

/// Snapshot of `[video]` before the split into `[video]` (`DEFAULT_VIDEO_EXTENSIONS`) and
/// `[ffmpeg]` (`DEFAULT_FFMPEG_EXTENSIONS`): the union of the two current defaults, every
/// FFmpeg-demuxable container/stream written under `[video]`.
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match under `[video]` with
/// `DEFAULT_VIDEO_EXTENSIONS`; the absent `[ffmpeg]` key then reads its default on load
/// (`src/formats/lists/list_store.rs::List::read`) and is written out. Any other edit is the user's
/// and kept.
pub const VIDEO_EXTENSIONS_BEFORE_THE_SPLIT: &str = "264,265,266,3g2,3gp,3gpp,apv,asf,av1,avc,avi,avs,avs2,avs3,bik,bk2,c93,cavs,cdg,cdxl,cin,cpk,dav,\
dif,divx,drc,dv,dvr-ms,evc,f4v,flm,flv,gxf,h261,h263,h264,h265,h266,h26l,hevc,ifv,imx,ismv,ivf,\
ivr,kux,m1v,m2p,m2t,m2ts,m2v,m4v,mj2,mjpeg,mjpg,mk3d,mkv,moflex,mov,mp4,mpe,mpeg,mpg,mpv,mts,mve,\
mvi,mxf,mxg,nsv,nut,obu,ogm,ogv,pmp,psp,qt,rcv,rm,rmvb,roq,rsd,smk,str,swf,thp,tod,tp,tr,ts,ty,\
ty+,usm,vc1,vc2,viv,vob,vro,vvc,vw,webm,wmv,wtv,xl,xmv,y4m,yop";

/// Default `[archive] extensions`: archives this app lists itself from their own table of contents
/// (`src/readers/archive_listing.rs`), plus zip-derived names read by the same zip reader: `jar`,
/// `apk`, `xpi`, `zipx`.
///
/// `tar.gz` is a name rather than an extension — the last dot of `sources.tar.gz` is `gz`, which is
/// not an archive name here — so a dotted entry matches the `.` -prefixed end of the lowercased
/// file name; `tgz` is matched by the last extension (`src/formats/archive_formats.rs::claims_in`,
/// `Entries::Compound`).
///
/// GOTCHA: `cbz` is `[ebook]`'s, not here (`ARCHIVE_EXTENSIONS_BEFORE_THE_COMICS`);
/// `src/readers/archive_listing.rs::extension_kind` still maps `cbz` to Zip if a user adds it back.
pub const DEFAULT_ARCHIVE_EXTENSIONS: &str = "7z,apk,jar,rar,tar,tar.gz,tgz,xpi,zip,zipx";

/// Snapshot of `[archive]` from while `cbz` was an archive entry.
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_ARCHIVE_EXTENSIONS`, dropping `cbz`; any other edit is kept. `cbz` is a comic now
/// (`src/readers/comic_preview.rs`, `DEFAULT_EBOOK_EXTENSIONS`).
///
/// GOTCHA: to restore the archive listing for `cbz`, add it to `[archive]` AND remove it from
/// `[ebook]`: `claim_ebook` is asked before `claim_archives` in `src/formats/routing.rs::CLAIMS`,
/// so with both lists claiming it the comic wins.
pub const ARCHIVE_EXTENSIONS_BEFORE_THE_COMICS: &str =
    "7z,apk,cbz,jar,rar,tar,tar.gz,tgz,xpi,zip,zipx";

/// Default `[office] extensions`: Word, Excel and PowerPoint formats, templates and slide shows
/// included. Read by the owning Office application where installed, else a render engine
/// (`src/formats/routing.rs::chain`, `Reader::Office`/`Reader::LibreOffice`).
pub const DEFAULT_OFFICE_EXTENSIONS: &str =
    "doc,docm,docx,dot,dotm,dotx,pot,potm,potx,pps,ppsm,ppsx,ppt,pptm,pptx,xls,xlsb,xlsm,xlsx,xlt,\
xltm,xltx";

/// Default `[ebook] extensions`: the three PDF spellings (`pdf`, `pdfa`, `epdf`) and the three
/// comic containers read for their first plate (`cbz` zip, `cbr` rar, `cbc` Calibre's zip of
/// per-comic folders with a `comics.txt`).
///
/// PDF page spellings are answered by `src/formats/ebook_formats.rs::page_spelling` and drawn by
/// `src/readers/pdf_preview.rs` (all three through the Windows PDF engine; `pdfa` is the archival
/// profile, `epdf` the encapsulated spelling). Comics are read directly by
/// `src/readers/comic_preview.rs` rather than by Calibre (which unpacks and re-encodes every plate
/// into a PDF: minutes for a ~100 MB comic vs milliseconds for page 1).
///
/// Deliberately absent: `[calibre]` books (`azw`, `azw3`, `azw4`, `djvu`, `epub`, `fb2`, `htmlz`,
/// `lit`, `lrf`, `mobi`, `pml`, `prc`, `snb`, `tcr`), `chm` (`[peazip]`: listing is immediate vs
/// Calibre's 2–3 s page), and every name another default list already claims.
pub const DEFAULT_EBOOK_EXTENSIONS: &str = "cbc,cbr,cbz,epdf,pdf,pdfa";

/// Default `[libre] extensions`: documents drawn by an installed LibreOffice that no other default
/// kind reads itself — older word processors, spreadsheets, presentations, drawings, open-document
/// formats and the engine's own filter names — plus the deliberate shared names `dif` and `dxf`
/// (see GOTCHA).
///
/// Membership rule: only names an installed engine's import filters declare, read from
/// `share/registry/*.xcd` — not the engine's advertised format list. A name no import filter
/// declares is a launch that answers nothing (or spins: see `swf`).
///
/// Deliberately absent because the file is about a document rather than one: `ase`, `gpl` (colour
/// palettes; `ase` is also `[magick]`'s Aseprite sprite), `oxt` (extension-package zip), `smf`
/// (StarMath vs MIDI ambiguity), `kth` (Keynote theme), `iqy` (web query). `swf` is deliberately
/// not here: the engine's filter chain spins at 100% CPU and never writes a page; FFmpeg's SWF
/// demuxer reads it, so it is in `[ffmpeg]` (`DEFAULT_FFMPEG_EXTENSIONS`).
///
/// Names removed from an earlier list because no importing filter declares them (or only an export
/// filter does): `qxp` (filter reads `qxd`, `qxt`), `pm3`/`pm4`/`pm5` (filter reads `pm`, `p65`,
/// `pm6`, `pmd`), `vssm`/`vst`/`vstm`/`vtx`/`vsx` (filter reads `vdx`, `vsd`, `vsdm`, `vsdx`,
/// `vstx`), `epub` (export filter only), and `agd`, `fhd`, `jtd`, `jtt`, `plt`, `pxl`, `rl`, `sdp`,
/// `sgf`, `sgl`, `uof`, `uop`, `uos`, `uot`, `vor` (no filter). A user can add any of them in
/// `config.ini`; it is asked from the next read.
///
/// GOTCHA: `dif` is also in `[ffmpeg]` (DV stream vs spreadsheet) and `dxf` is also in `[f3d]` (2D
/// sheet vs 3D mesh); both overlaps are deliberate (`src/formats/content_type/probe.rs::GUARDS`,
/// `src/formats/routing/tests.rs::SHARED`). `CLAIMS` asks `claim_libre` before `claim_design`,
/// `claim_magick` and `claim_vector`.
pub const DEFAULT_LIBRE_EXTENSIONS: &str = "123,602,abw,cdr,cgm,cmx,cwk,dbf,dif,dxf,fodg,fodp,fodt,gnm,gnumeric,hwp,key,lwp,mcw,met,mw,numbers,odb,odc,odf,odg,odm,odp,ods,odt,oth,otg,otm,otp,ots,ott,pages,pcd,pct,pcx,pdb,pm6,pmd,psw,pub,ras,sda,sdc,sdd,sdw,slk,stc,std,sti,stw,svm,sxd,sxg,sxi,sxm,sxw,vdx,vsd,vsdm,vsdx,vstx,wb2,wk1,wk3,wk4,wks,wpg,wq1,wq2,wpd,wps,wri,xlw,zabw,zmf";

/// Snapshot of `[libre]` before the names the engine cannot read were removed: `swf`, `qxp`, `pm3`
/// – `pm5`, `vssm`/`vst`/`vstm`/`vtx`/`vsx`, `epub`, `agd`, `fhd`, `jtd`, `jtt`, `plt`, `pxl`,
/// `rl`, `sdp`, `sgf`, `sgl`, `uof`, `uop`, `uos`, `uot`, `vor` (see `DEFAULT_LIBRE_EXTENSIONS`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_LIBRE_EXTENSIONS`, removing those names; any other edit is kept.
pub const LIBRE_EXTENSIONS_WITH_THE_NAMES_THE_ENGINE_CANNOT_READ: &str = "123,602,abw,agd,cdr,cgm,cmx,cwk,dbf,dif,dxf,epub,fhd,fodg,fodp,fodt,gnm,gnumeric,hwp,jtd,jtt,key,lwp,mcw,met,mw,numbers,odb,odc,odf,odg,odm,odp,ods,odt,oth,otg,otm,otp,ots,ott,pages,pcd,pct,pcx,pdb,plt,pm3,pm4,pm5,pm6,pmd,psw,pub,pxl,qxp,ras,rl,sda,sdc,sdd,sdp,sdw,sgf,sgl,slk,stc,std,sti,stw,svm,swf,sxd,sxg,sxi,sxm,sxw,uof,uop,uos,uot,vdx,vor,vsd,vsdm,vsdx,vssm,vst,vstm,vstx,vtx,vsx,wb2,wk1,wk3,wk4,wks,wpg,wq1,wq2,wpd,wps,wri,xlw,zabw,zmf";

/// Default `[magick] extensions`: picture formats ImageMagick reads that this app has no other
/// reader for, plus the fallback behind `[image]` decoders that fail
/// (`src/formats/routing.rs::chain`, `src/engines/imagemagick_render.rs`).
///
/// Built from `magick -list format` on the shipped engine, not from its advertised list; every name
/// here has a declared read coder. Engine-coder formats no other default list claims: `dcm`, `dcx`,
/// `dpx`, `fit`, `fits`, `fts`, `j2c`, `j2k`, `jp2`, `jpc`, `jpm`, `jpt`, `jng`, `mng`, `xcf`,
/// `xbm`, `xpm`, `sgi`, `vicar`, `wbmp`, `miff`. Camera raws, `cur` and `rle` moved to `[image]`
/// (`DEFAULT_IMAGE_EXTENSIONS`, `IMAGE_EXTENSIONS_BEFORE_THE_WIC_SPELLINGS`); the engine is now
/// their fallback, not their only reader.
///
/// Also here: registry-read names no preview ever asked for (e.g. `ase`, `aseprite`, `mac`, `pix`,
/// `rla`, `art`, `cut`, `wbinfo`, `fax`, `g3`, `g4`, `pgx`, `tim`, `tm2`, `rgf`, `pes`, `scr`,
/// `hrz`, `ipl`, `fl32`, `sct`, `jnx`, `cube`, `c2pa`, `pango`); second spellings whose sibling
/// another list owns and whose owner's engine cannot read them (`pict` vs `pct`, `sun` vs `ras`,
/// `pcds` vs `pcd`, `dxt1`/`dxt5` vs `dds`, `icb`/`vda`/`vst` vs `tga`, `picon` vs `ico`); and raw
/// sample dumps (`rgb`, `rgba`, `gray`, `cmyk`, `group4`, ...), headerless samples whose size is
/// computed from file length and the name's bits per pixel
/// (`src/engines/imagemagick_render.rs::raw_geometry`); a length matching no picture proportion
/// gives no preview.
///
/// Deliberately NOT here: names another default list owns (`pcx`, `pcd`, `pct`, `ras`, `wpg`,
/// `sti`, `cin`, `psd`, `exr`, `hdr`, `dds`, `qoi`, `svg`, `pmd`, `swf`, `flv`, `doc`, `xls`,
/// `ppt`, `cbz`, `cbr`, `cbc`, `lit`), fonts (`pfa`, `pfb`, `dfont`), document pages needing
/// delegates (PostScript/PDF, `xps`, `djvu`, `mvg`), engine notation names (`xc`, `canvas`, ...),
/// and `xwd` (no coder in this build's ImageMagick module set). See `src/formats/magick_formats.rs`
/// module docs.
///
/// GOTCHA: `mpc` is also in `[audio]` (Musepack) and audio is asked first; content settles the rest
/// (`src/formats/routing/tests.rs::SHARED`).
pub const DEFAULT_MAGICK_EXTENSIONS: &str =
    "aai,art,ase,aseprite,bayer,bayera,bgr,bgra,bgro,c2pa,cal,cals,cmyk,cmyka,cube,cut,\
dcm,dcx,dpx,dxt1,dxt5,fax,fit,fits,fl32,fts,ftxt,g3,g4,gray,graya,group4,hrz,icb,ipl,j2c,\
j2k,jng,jnx,jp2,jpc,jpm,jpt,mac,map,mat,mdc,miff,mng,mono,mpc,mtv,otb,pal,\
palm,pango,pcds,pes,pfm,pgx,phm,picon,pict,pix,pwp,rgb,rgb565,rgba,rgbo,rgf,rla,rmf,\
scr,sct,sf3,sfw,sgi,six,sixel,stegano,sun,tim,tm2,uyvy,vda,vicar,viff,vips,vst,wbinfo,wbmp,\
xbm,xcf,xpm,xv,ycbcr,ycbcra,yuv";

/// Snapshot of `[magick]` from while it held only the camera raws and the pictures beside them:
/// before the unasked-for registry names and the raw sample dumps were added (no `rle` either).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_MAGICK_EXTENSIONS`; any other edit is kept.
pub const MAGICK_EXTENSIONS_BEFORE_THE_REST: &str = "3fr,arw,cr2,cr3,crw,cur,dcm,dcr,dcx,dng,dpx,erf,fff,fit,fits,fts,iiq,j2c,j2k,jng,jp2,jpc,jpm,jpt,k25,kdc,mdc,mef,miff,mng,mos,mrw,nef,nrw,orf,pef,pfm,raf,raw,rmf,rw2,rwl,sgi,sr2,srf,srw,vicar,wbmp,x3f,xbm,xcf,xpm";

/// Snapshot of `[magick]` from while the camera raws, `cur` and `rle` were still entries (before
/// Windows codecs were found to decode them and `[image]` became the master picture bucket).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_MAGICK_EXTENSIONS`, removing those names so the app's/WIC readers are asked first
/// (`DEFAULT_IMAGE_EXTENSIONS`). Any other edit is kept.
pub const MAGICK_EXTENSIONS_BEFORE_THE_NATIVE_MOVES: &str = "3fr,aai,art,arw,ase,aseprite,bayer,bayera,bgr,bgra,bgro,c2pa,cal,cals,cmyk,cmyka,cr2,cr3,crw,cube,cur,cut,\
dcm,dcr,dcx,dng,dpx,dxt1,dxt5,erf,fax,fff,fit,fits,fl32,fts,ftxt,g3,g4,gray,graya,group4,hrz,icb,iiq,ipl,j2c,\
j2k,jng,jnx,jp2,jpc,jpm,jpt,k25,kdc,mac,map,mat,mdc,mef,miff,mng,mono,mos,mpc,mrw,mtv,nef,nrw,orf,otb,pal,\
palm,pango,pcds,pef,pes,pfm,pgx,phm,picon,pict,pix,pwp,raf,raw,rgb,rgb565,rgba,rgbo,rgf,rla,rle,rmf,rw2,rwl,\
scr,sct,sf3,sfw,sgi,six,sixel,sr2,srf,srw,stegano,sun,tim,tm2,uyvy,vda,vicar,viff,vips,vst,wbinfo,wbmp,x3f,\
xbm,xcf,xpm,xv,ycbcr,ycbcra,yuv";

/// Default `[peazip] extensions`: names an installed PeaZip's tools are asked about that are
/// archives, compressed streams or disk images rather than programs; equals the `[peazip]` row of
/// `README.md`.
///
/// Groups in written order: archives/installers nothing else here opens (`001`, `ar`, `arc`, `arj`,
/// `cab`, `chm`, `cpio`, `deb`, `esd`, `hfs`, `hfsx`, `hxs`, `iso`, `lha`, `lzh`, `msi`, `msp`,
/// `pkg`, `ppkg`, `rpm`, `swm`, `udf`, `udeb`, `wim`, `xar`, `xip`, `zpaq`); single-stream
/// compressors and their tarball spellings (`bcm`, `br`, `bz2`, `bzip2`, `gz`, `gzip`, `lpaq8`,
/// `lzma`, `xz`, `z`, `zst`; `taz`, `tbz`, `tbz2`, `tpz`, `txz`, `tzst`); disk images named as
/// their own (`apfs`, `cramfs`, `dmg`, `qcow`, `qcow2`, `squashfs`, `vdi`, `vhd`, `vhdx`, `vmdk`).
///
/// Backends: most names go to the console archiver; `arc` is FreeArc's, `zpaq` is zpaq's,
/// `zst`/`tzst` use Zstandard's tool (`src/formats/peazip_formats.rs::Backend::of`). `bcm`, `br`
/// and `lpaq8` have no listing command (the member name comes from the file's own name; nothing is
/// started). Single-stream names preview as one member (see `src/readers/archive_listing.rs`).
///
/// Move history: `lit` moved to `[calibre]` (`PEAZIP_EXTENSIONS_BEFORE_THE_EBOOKS`); `chm` went out
/// to `[calibre]` and back (`PEAZIP_EXTENSIONS_BEFORE_THE_HELP_FILE`).
///
/// Deliberately absent: names another default list reads (`7z`, `zip`, `rar`, `tar`, `zipx`, `jar`,
/// `apk`, `xpi`, `cbz`, `cbr`, `cbc`, `lit`, `tgz`, `pmd`, `swf`, `flv`, `doc`, `xls`, `ppt`);
/// programs (`exe`, `dll`, `sys`, `obj`, `elf`, `macho`, `te`, `b64`, `ihex`, `simg`, `uefif`,
/// `scap`, `lpimg`, `nsis`, `mslz`, `mub`); ambiguous word extensions (`img`, `ext`, `ext2`,
/// `ext3`, `ext4`, `fat`, `ntfs`, `apm`, `mbr`, `gpt`); codecs with no format/tool (`lz4`, `lz5`,
/// `lizard`, `flzma2`); names with no tool (`pea`, `paq8`; `upx` packs executables, not archives —
/// see `TODO.md`); `lzma86` and `base64` (no need for an engine).
///
/// GOTCHA: `vhd` (Virtual PC disk image) and `gz` (bare gzip vs `tar.gz`) are also claimed by
/// another list; `vhd` is shared with `[text]` (VHDL source) and content guard picks text for text
/// heads (`src/formats/content_type/probe.rs::GUARDS`, `src/formats/routing/tests.rs::SHARED`).
pub const DEFAULT_PEAZIP_EXTENSIONS: &str =
    "001,apfs,ar,arc,arj,bcm,br,bz2,bzip2,cab,chm,cpio,cramfs,deb,dmg,esd,gz,gzip,\
hfs,hfsx,hxs,iso,lha,lpaq8,lzh,lzma,msi,msp,pkg,ppkg,qcow,qcow2,rpm,squashfs,swm,\
taz,tbz,tbz2,tpz,txz,tzst,udf,udeb,vdi,vhd,vhdx,vmdk,wim,xar,xip,xz,z,zpaq,zst";

/// Snapshot of `[peazip]` from the build where `chm` was `[calibre]`'s (equals
/// `DEFAULT_PEAZIP_EXTENSIONS` minus `chm`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_PEAZIP_EXTENSIONS`, restoring `chm`; any other edit is kept. `chm` is the only name to
/// move twice (`[peazip]` -> `[calibre]` -> `[peazip]`): Calibre's page takes two to three seconds,
/// the archiver's listing is immediate (`src/formats/peazip_formats.rs`,
/// `DEFAULT_CALIBRE_EXTENSIONS`).
pub const PEAZIP_EXTENSIONS_BEFORE_THE_HELP_FILE: &str =
    "001,apfs,ar,arc,arj,bcm,br,bz2,bzip2,cab,cpio,cramfs,deb,dmg,esd,gz,gzip,\
hfs,hfsx,hxs,iso,lha,lpaq8,lzh,lzma,msi,msp,pkg,ppkg,qcow,qcow2,rpm,squashfs,swm,\
taz,tbz,tbz2,tpz,txz,tzst,udf,udeb,vdi,vhd,vhdx,vmdk,wim,xar,xip,xz,z,zpaq,zst";

/// Snapshot of `[peazip]` while `chm` and `lit` were entries (before both moved to `[calibre]`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_PEAZIP_EXTENSIONS`, which drops `lit` and keeps `chm` (moved back later); any other
/// edit is kept. A user who wants the listing back for `lit` adds it to `[peazip]`: `claim_peazip`
/// is asked before `claim_calibre` in `src/formats/routing.rs::CLAIMS`
/// (`src/formats/calibre_formats.rs`).
pub const PEAZIP_EXTENSIONS_BEFORE_THE_EBOOKS: &str =
    "001,apfs,ar,arc,arj,bcm,br,bz2,bzip2,cab,chm,cpio,cramfs,deb,dmg,esd,gz,gzip,\
hfs,hfsx,hxs,iso,lha,lit,lpaq8,lzh,lzma,msi,msp,pkg,ppkg,qcow,qcow2,rpm,squashfs,swm,\
taz,tbz,tbz2,tpz,txz,tzst,udf,udeb,vdi,vhd,vhdx,vmdk,wim,xar,xip,xz,z,zpaq,zst";

/// Snapshot of `[peazip]` from before the other backends were driven: `DEFAULT_PEAZIP_EXTENSIONS`
/// minus `arc`, `zpaq`, `br`, `bcm`, `lpaq8` (still has `chm` and `lit`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_PEAZIP_EXTENSIONS`, adding those five and applying the later `chm`/`lit` moves; any
/// other edit is kept. Written in the order the file held then.
pub const PEAZIP_EXTENSIONS_BEFORE_THE_BACKENDS: &str =
    "001,apfs,ar,arj,bz2,bzip2,cab,chm,cpio,cramfs,deb,dmg,esd,gz,gzip,\
hfs,hfsx,hxs,iso,lha,lit,lzh,lzma,msi,msp,pkg,ppkg,qcow,qcow2,rpm,squashfs,swm,\
taz,tbz,tbz2,tpz,txz,tzst,udf,udeb,vdi,vhd,vhdx,vmdk,wim,xar,xip,xz,z,zst";

/// Default `[calibre] extensions`: ebook formats an installed Calibre's `ebook-convert` reads as
/// input that no other default list claims.
///
/// Groups (see `src/formats/calibre_formats.rs` module docs): Kindle/Mobipocket `azw`, `azw3`,
/// `azw4`, `mobi`, `prc`; `lit` (Microsoft Reader; `chm` is `[peazip]`'s); open/single-reader
/// `djvu`, `epub`, `fb2`, `lrf`; dedicated readers/engine `htmlz`, `pml`, `snb`, `tcr`.
///
/// Deliberately absent: names other default lists claim (`cbz`, `cbr`, `cbc` ebooks; `docx`, `odt`,
/// `pdb`; `html`, `rtf`, `txt`; `pdf`), `rb` (text list), `lrx` (protected Sony spelling), and
/// names the engine cannot read (`tpz`; `kfx` needs a plugin).
pub const DEFAULT_CALIBRE_EXTENSIONS: &str =
    "azw,azw3,azw4,djvu,epub,fb2,htmlz,lit,lrf,mobi,pml,prc,snb,tcr";

/// Default `[f3d] extensions`: model, scene and dataset formats read by an installed f3d — f3d
/// 4.0.1's `--list-readers` list minus names other default lists claim.
///
/// Excluded because another default list already claims them: pictures (`bmp`, `exr`, `hdr`,
/// `jpeg`, `jpg`, `png`, `tga`, `tif`, `tiff`, `webp` -> `[image]`), `dcm` (`[magick]`), `pcd`
/// (`[libre]`), `drc` (`[ffmpeg]`).
///
/// `dxf` is the one name here a second default list also claims (`[libre]`): f3d reads only the 3D
/// half (meshes), the render engine imports the 2D sheet, and which kind wins is decided by the
/// file body (`src/formats/model_formats/dxf.rs`, `src/formats/routing.rs::claim_models`). Every
/// other name here is in no other default list.
///
/// Extra rules: f3d's single-character names (`e`, `g`, `x`) are dropped as too broad for a file
/// manager; the list is lowercase, deduplicated and alphabetical (lookup is by lowercased name).
///
/// `obj` (also compiled object file) and `bin` (shared extension) stay because the renderer is
/// asked for them; a file whose front is not a model is refused before launch by
/// `src/formats/model_formats.rs::claims_content` (`src/formats/f3d_render.rs`). `stl`, `3mf`,
/// `gltf` and `ply` are the common user model names that justify the kind.
pub const DEFAULT_F3D_EXTENSIONS: &str =
    "210,3ds,3mf,abc,amf,bin,bpf,brep,cdf,csd,dae,dxf,ex2,exo,fbx,fcstd,glb,gltf,gml,ifc,iges,igs,\
las,laz,mdl,mha,mhd,nc,ncdf,nhdr,nrrd,obj,off,p21,pic,ply,pts,ptx,qi,sbet,slpk,splat,spz,\
step,stl,stp,stpnc,usd,usda,usdc,usdz,vdb,vrml,vti,vtk,vtkhdf,vtm,vtp,vtr,vts,vtu,wrl,xbf";

/// Snapshot of `[f3d]` from before `dxf` was added (equals `DEFAULT_F3D_EXTENSIONS` minus `dxf`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with `DEFAULT_F3D_EXTENSIONS`,
/// adding `dxf`; any other edit is kept.
///
/// GOTCHA: matching is entry-set only — a current list with a user's `dxf` removed equals this
/// snapshot and gets `dxf` back (`src/formats/lists/list_store.rs::repair_older_lists`).
pub const F3D_EXTENSIONS_BEFORE_DXF: &str =
    "210,3ds,3mf,abc,amf,bin,bpf,brep,cdf,csd,dae,ex2,exo,fbx,fcstd,glb,gltf,gml,ifc,iges,igs,\
las,laz,mdl,mha,mhd,nc,ncdf,nhdr,nrrd,obj,off,p21,pic,ply,pts,ptx,qi,sbet,slpk,splat,spz,\
step,stl,stp,stpnc,usd,usda,usdc,usdz,vdb,vrml,vti,vtk,vtkhdf,vtm,vtp,vtr,vts,vtu,wrl,xbf";

/// Snapshot of `[calibre]` from the build where `chm` was drawn by Calibre (equals
/// `DEFAULT_CALIBRE_EXTENSIONS` plus `chm`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_CALIBRE_EXTENSIONS`, dropping `chm`; any other edit is kept. `chm` is `[peazip]`'s
/// again: immediate listing beats Calibre's two-to-three-second page
/// (`src/formats/peazip_formats.rs`).
pub const CALIBRE_EXTENSIONS_WITH_THE_HELP_FILE: &str =
    "azw,azw3,azw4,chm,djvu,epub,fb2,htmlz,lit,lrf,mobi,pml,prc,snb,tcr";

/// Snapshot of `[calibre]` from before `chm` and `lit` became Calibre names (no `chm`, no `lit`).
///
/// CONTRACT: `repair_older_lists` replaces an exact-entry-set match with
/// `DEFAULT_CALIBRE_EXTENSIONS`, adding `lit` (the name that stayed; `chm` went back to
/// `[peazip]`); any other edit is kept. Both names were `[peazip]`'s before the move, and both
/// older `[calibre]` spellings (`CALIBRE_EXTENSIONS_WITH_THE_HELP_FILE` and this one) are in
/// `CALIBRE.before` so either is repaired to the current default.
pub const CALIBRE_EXTENSIONS_BEFORE_THE_EBOOKS: &str =
    "azw,azw3,azw4,djvu,epub,fb2,htmlz,lrf,mobi,pml,prc,snb,tcr";

/// Default `[text] extensions`: file extensions previewed as text (syntax-highlighted or plain).
///
/// Written to `config.ini` on first run and read back; editing the list is a config edit, not a
/// rebuild. Any extension here without a matching syntax definition still previews as plain text
/// (`src/text/text_preview/document.rs`).
///
/// GOTCHA: `ts` and `mts` are shared with `[video]` (TypeScript vs MPEG transport stream); the
/// video gate settles those two by content (`src/formats/video_formats.rs::looks_like_mpegts`) and
/// a non-stream file falls through to text. Every other extension here is disjoint from the default
/// image, video and PDF lists.
pub const DEFAULT_TEXT_EXTENSIONS: &str =
    "adb,adoc,ads,asciidoc,asm,asp,aspx,astro,awk,bash,bat,bib,bzl,c,cc,cfg,cg,cjs,clj,cljc,cljs,\
cmake,cmd,comp,conf,cpp,cs,csh,cshtml,css,csv,csx,cts,cxx,d,dart,diff,diz,edn,ejs,el,elm,env,erb,\
erl,ex,exs,f,f03,f77,f90,f95,fish,for,frag,fs,fsi,fsx,ftn,fx,geom,glsl,go,gql,gradle,graphql,\
groovy,h,haml,hbs,hcl,hh,hlsl,hpp,hrl,hs,htm,html,hxx,inc,ini,ipynb,java,jl,js,json,json5,jsonc,\
jsonl,jsp,jsx,ksh,kt,kts,latex,less,lhs,liquid,lisp,ll,lock,log,lsp,lua,m,mak,man,markdown,md,\
mdown,metal,mjs,mk,mkd,ml,mli,mm,mts,mustache,nasm,nfo,nim,ninja,nix,njk,org,pas,patch,php,phtml,\
pl,plist,pm,properties,proto,ps1,psd1,psm1,py,pyi,pyw,r,rake,rb,rkt,rmd,rs,rst,rtf,s,sass,scala,\
scm,scss,sh,slim,sol,sql,srt,ss,styl,sv,svelte,svh,swift,tcl,tex,text,tf,tfvars,toml,ts,tsv,tsx,\
twig,txt,v,vbs,vert,vhd,vhdl,vtt,vue,wat,wgsl,xhtml,xml,xsd,xsl,xslt,yaml,yml,zig,zsh";

/// Default `[text] names`: whole file names previewed as text (repository files with no extension).
///
/// Lookup is case-insensitive on the lowercased file name with a leading dot stripped
/// (`src/formats/text_formats.rs::lookup_name`); the list is sanitized the same way
/// (`sanitize_names` drops leading dots), so `.gitignore` is stored and looked up as `gitignore`.
/// Entries are ordered by that dotless key, and a file matches if either the names list or the
/// extensions list claims it.
///
/// Examples: `.gitignore` has no extension (the dot begins its name); `LICENSE`, `Makefile` and
/// `Dockerfile` have no dot; all are entries here (the source constant keeps the leading dot for
/// readability).
pub const DEFAULT_TEXT_NAMES: &str = "authors,.babelrc,brewfile,caddyfile,changelog,changes,.clang-format,.clang-tidy,cmakelists.txt,\
code_of_conduct,containerfile,contributing,contributors,copying,copyright,dockerfile,\
.dockerignore,.editorconfig,.env,.env.example,.env.local,.eslintignore,.eslintrc,gemfile,\
.gitattributes,.gitconfig,.gitignore,.gitkeep,.gitmodules,gnumakefile,.golangci.yml,history,\
.htaccess,install,jenkinsfile,justfile,licence,license,.mailmap,makefile,makefile.am,makefile.in,\
notice,.npmignore,.prettierignore,.prettierrc,procfile,rakefile,readme,.rustfmt.toml,security,\
.stylelintrc,unlicense,vagrantfile";

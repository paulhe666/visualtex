//! Removal of the old local OCR (private Python + PaddleOCR/PaddleX, VisualTeX <= 1.3.x).
//!
//! Where the old versions put it (pass these as candidates; only real OCR roots are deleted):
//!
//! Windows (`apps/windows/src-tauri/src/ocr/paths.rs`, `storage.rs`):
//! - `%LOCALAPPDATA%\VisualTeXData\ocr-runtime`: the default root.
//! - `%APPDATA%\com.visualtex.studio\ocr-runtime`: the older default (Tauri `app_data_dir`).
//! - The root the user chose in the OCR dialog, recorded as `runtimeRoot` in
//!   `%APPDATA%\VisualTeX\ocr-storage.json` ([`read_legacy_storage_config`]); usually
//!   `<chosen folder>\VisualTeX-OCR`, always with the marker `.visualtex-ocr-root.json`
//!   (`{"schemaVersion":1,"product":"VisualTeX","kind":"ocr-runtime",...}`).
//! - `VisualTeX-OCR` under `%APPDATA%`, `%LOCALAPPDATA%`, `%USERPROFILE%` and
//!   `%USERPROFILE%\Documents` (the folders the old dialog offered; also what
//!   `scripts/remove_visualtex_leftovers.ps1` cleans).
//! - After removing, the app deletes `%APPDATA%\VisualTeX\ocr-storage.json` itself (a file, not a
//!   root). NOT legacy OCR data: `%APPDATA%\com.visualtex.studio\ocr\` (online provider settings)
//!   and the new `%LOCALAPPDATA%\VisualTeXData\ocr-models\`.
//!
//! macOS (`apps/macos/src-tauri/src/ocr/paths.rs`):
//! - `~/Library/Application Support/com.visualtex.studio/ocr-runtime` (the only root).
//!
//! [`windows_legacy_candidates`] and [`macos_legacy_candidates`] build these lists from the base
//! folders.
//!
//! A candidate is deleted only if it is a real folder (not a link/junction) and looks like a
//! VisualTeX OCR root: it holds a VisualTeX marker, or a private Python (`python/` or `venv/`)
//! next to a PaddleX cache (`cache/paddlex`), or it is named `ocr-runtime` inside
//! `com.visualtex.studio` / `VisualTeXData`. Deletion never follows links: symlinks, junctions and
//! other reparse points inside the tree are removed as links (not entered) before anything else in
//! their folder is touched.

use std::fs;
use std::io;
use std::path::{Path, PathBuf};

use serde::Serialize;

pub const LEGACY_MARKER_FILE: &str = ".visualtex-ocr-root.json";
pub const LEGACY_STORAGE_CONFIG_FILE: &str = "ocr-storage.json";
pub const LEGACY_STORAGE_DIRECTORY_NAME: &str = "VisualTeX-OCR";

/// One legacy root that was found (serde: camelCase).
#[derive(Clone, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RemovedPath {
    pub path: PathBuf,
    /// Why it counted as a legacy root: `marker`, `python-paddle` or `ocr-runtime`.
    pub reason: &'static str,
    /// The folder is gone.
    pub removed: bool,
    /// First error when something could not be deleted (files in use); the rest was deleted.
    pub error: Option<String>,
}

/// `runtimeRoot` of the old storage configuration (`%APPDATA%\VisualTeX\ocr-storage.json`).
pub fn read_legacy_storage_config(config_path: &Path) -> Option<PathBuf> {
    let bytes = fs::read(config_path).ok()?;
    let value: serde_json::Value = serde_json::from_slice(&bytes).ok()?;
    let root = value.get("runtimeRoot")?.as_str()?.trim();
    (!root.is_empty()).then(|| PathBuf::from(root))
}

/// The Windows candidates (see the module doc) from `%APPDATA%`, `%LOCALAPPDATA%`,
/// `%USERPROFILE%` and the Documents folder; includes the configured root if the old
/// configuration exists.
pub fn windows_legacy_candidates(appdata: &Path, local_appdata: &Path, userprofile: &Path, documents: Option<&Path>) -> Vec<PathBuf> {
    let mut out = Vec::new();
    if let Some(root) = read_legacy_storage_config(&appdata.join("VisualTeX").join(LEGACY_STORAGE_CONFIG_FILE)) {
        out.push(root);
    }
    out.push(local_appdata.join("VisualTeXData").join("ocr-runtime"));
    out.push(appdata.join("com.visualtex.studio").join("ocr-runtime"));
    for base in [Some(appdata), Some(local_appdata), Some(userprofile), Some(&userprofile.join("Documents")), documents].into_iter().flatten() {
        out.push(base.join(LEGACY_STORAGE_DIRECTORY_NAME));
    }
    out
}

/// The macOS candidate from the app data folder (`~/Library/Application Support/com.visualtex.studio`).
pub fn macos_legacy_candidates(app_data_dir: &Path) -> Vec<PathBuf> {
    vec![app_data_dir.join("ocr-runtime")]
}

/// Deletes the candidates that are legacy OCR roots (see the module doc) and reports them;
/// candidates that are missing or do not qualify are skipped silently. Duplicates are handled.
pub fn remove_legacy_ocr_data(candidates: &[PathBuf]) -> Vec<RemovedPath> {
    let mut done: Vec<PathBuf> = Vec::new();
    let mut out = Vec::new();
    for candidate in candidates {
        let Some(reason) = legacy_root_reason(candidate) else { continue };
        let key = candidate.canonicalize().unwrap_or_else(|_| candidate.clone());
        if done.contains(&key) {
            continue;
        }
        done.push(key);
        let error = remove_tree(candidate).err().map(|e| e.to_string());
        out.push(RemovedPath { path: candidate.clone(), reason, removed: fs::symlink_metadata(candidate).is_err(), error });
    }
    out
}

/// Why `path` is a legacy OCR root, or `None`.
pub fn legacy_root_reason(path: &Path) -> Option<&'static str> {
    if !path.is_absolute() || path.parent().is_none_or(|p| p.parent().is_none()) {
        return None; // relative paths, `/`, `C:\` and their direct children are never roots
    }
    let meta = fs::symlink_metadata(path).ok()?;
    if is_link(&meta) || !meta.is_dir() {
        return None;
    }
    if marker_is_valid(&path.join(LEGACY_MARKER_FILE)) {
        return Some("marker");
    }
    let real_dir = |p: PathBuf| fs::symlink_metadata(p).is_ok_and(|m| m.is_dir() && !is_link(&m));
    if (real_dir(path.join("python")) || real_dir(path.join("venv"))) && real_dir(path.join("cache").join("paddlex")) {
        return Some("python-paddle");
    }
    let name = path.file_name()?.to_string_lossy().to_ascii_lowercase();
    let parent = path.parent()?.file_name()?.to_string_lossy().to_ascii_lowercase();
    if name == "ocr-runtime" && (parent == "com.visualtex.studio" || parent == "visualtexdata") {
        return Some("ocr-runtime");
    }
    None
}

fn marker_is_valid(path: &Path) -> bool {
    let Ok(meta) = fs::symlink_metadata(path) else { return false };
    if !meta.is_file() || meta.len() > 64 * 1024 {
        return false;
    }
    let Some(value) = fs::read(path).ok().and_then(|b| serde_json::from_slice::<serde_json::Value>(&b).ok()) else {
        return false;
    };
    value.get("product").and_then(|v| v.as_str()) == Some("VisualTeX") && value.get("kind").and_then(|v| v.as_str()) == Some("ocr-runtime")
}

/// A symlink, or on Windows any reparse point (junction, mount point, cloud placeholder).
pub(crate) fn is_link(meta: &fs::Metadata) -> bool {
    if meta.file_type().is_symlink() {
        return true;
    }
    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        const FILE_ATTRIBUTE_REPARSE_POINT: u32 = 0x400;
        if meta.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 {
            return true;
        }
    }
    false
}

/// Removes a link itself, never its target.
fn remove_link(path: &Path, meta: &fs::Metadata) -> io::Result<()> {
    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        const FILE_ATTRIBUTE_DIRECTORY: u32 = 0x10;
        if meta.file_attributes() & FILE_ATTRIBUTE_DIRECTORY != 0 {
            // A directory junction/symlink: RemoveDirectoryW deletes the link, not the target.
            return fs::remove_dir(path);
        }
    }
    let _ = meta;
    fs::remove_file(path)
}

fn remove_file(path: &Path) -> io::Result<()> {
    match fs::remove_file(path) {
        Err(e) if e.kind() == io::ErrorKind::PermissionDenied => {
            // Read-only files (Python installs have some) on Windows.
            let mut perms = fs::metadata(path)?.permissions();
            #[allow(clippy::permissions_set_readonly_false)]
            perms.set_readonly(false);
            fs::set_permissions(path, perms)?;
            fs::remove_file(path)
        }
        other => other,
    }
}

/// Deletes a folder tree without following links. A link given as `path` is removed as a link.
/// Keeps going after errors and returns the first one.
pub(crate) fn remove_tree(path: &Path) -> io::Result<()> {
    let meta = fs::symlink_metadata(path)?;
    if is_link(&meta) {
        return remove_link(path, &meta);
    }
    if !meta.is_dir() {
        return remove_file(path);
    }
    let mut first_error: Option<io::Error> = None;
    let mut keep = |r: io::Result<()>| {
        if let Err(e) = r {
            first_error.get_or_insert(e);
        }
    };
    let entries: Vec<_> = match fs::read_dir(path) {
        Ok(rd) => rd.filter_map(Result::ok).map(|e| e.path()).collect(),
        Err(e) => return Err(e),
    };
    // Links first, so nothing below is ever reached through one.
    let mut dirs = Vec::new();
    let mut files = Vec::new();
    for p in entries {
        match fs::symlink_metadata(&p) {
            Ok(m) if is_link(&m) => keep(remove_link(&p, &m)),
            Ok(m) if m.is_dir() => dirs.push(p),
            Ok(_) => files.push(p),
            Err(e) => keep(Err(e)),
        }
    }
    for p in files {
        keep(remove_file(&p));
    }
    for p in dirs {
        keep(remove_tree(&p));
    }
    keep(fs::remove_dir(path));
    match first_error {
        Some(e) => Err(e),
        None => Ok(()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn temp(name: &str) -> PathBuf {
        let p = std::env::temp_dir().join(format!("vtx-legacy-{name}-{}", std::process::id()));
        let _ = remove_tree(&p);
        fs::create_dir_all(&p).unwrap();
        p
    }

    #[test]
    fn removes_only_legacy_roots_and_never_follows_links() {
        let base = temp("roots");
        // A marker root with a symlink pointing outside the tree.
        let outside = base.join("outside");
        fs::create_dir_all(&outside).unwrap();
        fs::write(outside.join("keep.txt"), b"keep").unwrap();
        let marker_root = base.join("chosen").join("VisualTeX-OCR");
        fs::create_dir_all(marker_root.join("python")).unwrap();
        fs::write(marker_root.join(LEGACY_MARKER_FILE), br#"{"schemaVersion":1,"product":"VisualTeX","kind":"ocr-runtime","runtimeId":"x","createdAtMs":1}"#).unwrap();
        fs::write(marker_root.join("python").join("python.exe"), b"x").unwrap();
        #[cfg(unix)]
        {
            std::os::unix::fs::symlink(&outside, marker_root.join("link-out")).unwrap();
            std::os::unix::fs::symlink(outside.join("keep.txt"), marker_root.join("python").join("file-link")).unwrap();
        }
        // Python + PaddleX layout without a marker.
        let paddle_root = base.join("other");
        fs::create_dir_all(paddle_root.join("venv").join("bin")).unwrap();
        fs::create_dir_all(paddle_root.join("cache").join("paddlex").join("official_models")).unwrap();
        // ocr-runtime under VisualTeX's data folder.
        let data_root = base.join("VisualTeXData").join("ocr-runtime");
        fs::create_dir_all(data_root.join("logs")).unwrap();
        // Not legacy: an unrelated ocr-runtime, a folder with a foreign marker, a missing path.
        let unrelated = base.join("someapp").join("ocr-runtime");
        fs::create_dir_all(&unrelated).unwrap();
        let foreign = base.join("foreign");
        fs::create_dir_all(&foreign).unwrap();
        fs::write(foreign.join(LEGACY_MARKER_FILE), br#"{"product":"Other","kind":"ocr-runtime"}"#).unwrap();

        let candidates = vec![
            marker_root.clone(),
            marker_root.clone(),
            paddle_root.clone(),
            data_root.clone(),
            unrelated.clone(),
            foreign.clone(),
            base.join("missing"),
            PathBuf::from("relative/ocr-runtime"),
        ];
        #[cfg(unix)]
        let candidates = {
            let mut c = candidates;
            let link_root = base.join("VisualTeXData2");
            fs::create_dir_all(&link_root).unwrap();
            std::os::unix::fs::symlink(&outside, link_root.join("ocr-runtime")).unwrap();
            c.push(link_root.join("ocr-runtime"));
            c
        };
        let removed = remove_legacy_ocr_data(&candidates);
        let reasons: Vec<(&Path, &str)> = removed.iter().map(|r| (r.path.as_path(), r.reason)).collect();
        assert_eq!(reasons, vec![(marker_root.as_path(), "marker"), (paddle_root.as_path(), "python-paddle"), (data_root.as_path(), "ocr-runtime")]);
        assert!(removed.iter().all(|r| r.removed && r.error.is_none()), "{removed:?}");
        assert!(!marker_root.exists() && !paddle_root.exists() && !data_root.exists());
        assert!(unrelated.is_dir() && foreign.is_dir());
        assert_eq!(fs::read(outside.join("keep.txt")).unwrap(), b"keep");
        remove_tree(&base).unwrap();
    }

    #[test]
    fn candidate_lists() {
        let base = temp("cands");
        let appdata = base.join("Roaming");
        fs::create_dir_all(appdata.join("VisualTeX")).unwrap();
        fs::write(appdata.join("VisualTeX").join(LEGACY_STORAGE_CONFIG_FILE), br#"{"schemaVersion":1,"runtimeRoot":"D:\\Tools\\VisualTeX-OCR","updatedAtMs":1}"#).unwrap();
        let c = windows_legacy_candidates(&appdata, &base.join("Local"), &base.join("User"), None);
        assert_eq!(c[0], PathBuf::from("D:\\Tools\\VisualTeX-OCR"));
        assert!(c.contains(&base.join("Local").join("VisualTeXData").join("ocr-runtime")));
        assert!(c.contains(&appdata.join("com.visualtex.studio").join("ocr-runtime")));
        assert!(c.contains(&base.join("User").join("Documents").join("VisualTeX-OCR")));
        assert_eq!(macos_legacy_candidates(Path::new("/a/com.visualtex.studio")), vec![PathBuf::from("/a/com.visualtex.studio/ocr-runtime")]);
        remove_tree(&base).unwrap();
    }
}

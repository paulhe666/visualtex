//! The model pack: one zip with the four int8 MathCraft model folders exactly as upstream
//! releases them (each with its `LICENSE`) plus `pack.json`:
//!
//! ```text
//! VisualTeX-OCR-MathCraft-int8-v1.zip
//!   pack.json
//!   mathcraft-formula-det-cpu-int8/{LICENSE, mathcraft-mfd.onnx}
//!   mathcraft-formula-rec-cpu-int8/{LICENSE, config.json, encoder_model.onnx, ...}
//!   mathcraft-text-det/{LICENSE, ppocrv5_mobile_det.onnx}
//!   mathcraft-text-rec/{LICENSE, ppocrv5_keys.txt, ppocrv5_mobile_rec.onnx}
//! ```
//!
//! `pack.json` (format 1): `{"format": 1, "name", "version", "upstream": {repository, release,
//! manifest, package, commit}, "models": [{"id", "version", "files": [{"path", "sha256",
//! "size"}]}]}`; `path` is relative to the model folder. `tools/make_model_pack.py` writes it.
//!
//! The installed folder (`models_root`, e.g. `<app data>/ocr-models/mathcraft-int8`) is the zip's
//! content, so it is also a valid `MATHCRAFT_HOME`. [`install_pack`] trusts nothing in the zip:
//! every file must be one this crate knows ([`crate::models::MODELS`] + the licence file) with
//! the crate's SHA-256, nothing may be missing or extra, and the folder only replaces the old one
//! after everything is extracted and checked.

use std::collections::{BTreeMap, BTreeSet};
use std::fs::{self, File};
use std::io::{self, Read, Write};
use std::path::{Path, PathBuf};
use std::time::{SystemTime, UNIX_EPOCH};

use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};

use super::{hex, legacy, ServiceError, ServiceResult};
use crate::models::{self, MODELS, MODEL_LICENSE_FILE, MODEL_LICENSE_SHA256};

pub const PACK_FORMAT: u32 = 1;
pub const PACK_NAME: &str = "VisualTeX-OCR-MathCraft-int8";
pub const PACK_VERSION: u32 = 1;
pub const PACK_MANIFEST_FILE: &str = "pack.json";
/// The published pack (built by `tools/make_model_pack.py`; deterministic).
pub const PACK_FILE_NAME: &str = "VisualTeX-OCR-MathCraft-int8-v1.zip";
pub const PACK_URL: &str = "https://download.visualtex.pauljianliao.com/ocr-models/mathcraft-int8/VisualTeX-OCR-MathCraft-int8-v1.zip";
pub const PACK_SHA256: &str = "ee5c7ef3dbb38fb624189dac6a7d6a60cd9b282cdc16919215b06da105d116c3";
pub const PACK_SIZE: u64 = 63_550_079;
/// Folder name under `<app data>/ocr-models/` the apps install into.
pub const PACK_INSTALL_DIR: &str = "mathcraft-int8";

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub struct PackUpstream {
    pub repository: String,
    pub release: String,
    pub manifest: String,
    pub package: String,
    pub commit: String,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub struct PackFile {
    /// Relative to the model folder, `/`-separated.
    pub path: String,
    pub sha256: String,
    pub size: u64,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub struct PackModel {
    pub id: String,
    pub version: String,
    pub files: Vec<PackFile>,
}

/// `pack.json`.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub struct PackManifest {
    pub format: u32,
    pub name: String,
    pub version: u32,
    pub upstream: PackUpstream,
    pub models: Vec<PackModel>,
}

/// What is installed (serde: camelCase).
#[derive(Clone, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PackInfo {
    pub root: PathBuf,
    pub name: String,
    pub version: u32,
    /// Upstream release of the models (MathCraft-Models `v2.0.0`).
    pub upstream_release: String,
    pub models: Vec<String>,
    pub files: usize,
    pub bytes: u64,
}

impl PackInfo {
    fn from_manifest(root: &Path, m: &PackManifest) -> Self {
        PackInfo {
            root: root.to_path_buf(),
            name: m.name.clone(),
            version: m.version,
            upstream_release: m.upstream.release.clone(),
            models: m.models.iter().map(|x| x.id.clone()).collect(),
            files: m.models.iter().map(|x| x.files.len()).sum(),
            bytes: m.models.iter().flat_map(|x| &x.files).map(|f| f.size).sum(),
        }
    }
}

/// Result of [`verify`] (serde: camelCase).
#[derive(Clone, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PackStatus {
    pub root: PathBuf,
    /// The folder exists.
    pub installed: bool,
    /// Every model file is present and has the right SHA-256: OCR can run.
    pub ready: bool,
    /// `pack.json` of the installed pack, when readable.
    pub pack: Option<PackInfo>,
    /// `<model-id>/<file>` paths that do not exist.
    pub missing: Vec<String>,
    /// `<model-id>/<file>` paths that exist but fail the check.
    pub corrupt: Vec<String>,
}

/// Every file of the pack: `<model-id>/<file>` -> sha256 (the crate's manifest + the licences).
fn expected_files() -> BTreeMap<String, &'static str> {
    let mut map = BTreeMap::new();
    for m in &MODELS {
        for &(name, sha) in m.files {
            map.insert(format!("{}/{name}", m.id), sha);
        }
        map.insert(format!("{}/{MODEL_LICENSE_FILE}", m.id), MODEL_LICENSE_SHA256);
    }
    map
}

/// Builds the manifest for the models under `source` (used by the tests; the release pack is made
/// by `tools/make_model_pack.py` with the same rules). Fails if a file is missing or wrong.
pub fn manifest_for_dir(source: &Path) -> ServiceResult<PackManifest> {
    let mut out = Vec::new();
    for m in &MODELS {
        let mut names: Vec<&str> = m.files.iter().map(|f| f.0).collect();
        names.push(MODEL_LICENSE_FILE);
        names.sort_unstable();
        let mut files = Vec::new();
        for name in names {
            let path = source.join(m.id).join(name);
            let size = fs::metadata(&path).map_err(|e| ServiceError::io(path.display(), e))?.len();
            let sha = models::sha256_file(&path).map_err(|e| ServiceError::io(path.display(), e))?;
            files.push(PackFile { path: name.to_string(), sha256: sha, size });
        }
        out.push(PackModel { id: m.id.to_string(), version: m.version.to_string(), files });
    }
    let manifest = PackManifest { format: PACK_FORMAT, name: PACK_NAME.into(), version: PACK_VERSION, upstream: upstream(), models: out };
    check_manifest(&manifest)?;
    Ok(manifest)
}

fn upstream() -> PackUpstream {
    PackUpstream {
        repository: "https://github.com/SakuraMathcraft/MathCraft-Models".into(),
        release: models::UPSTREAM_RELEASE.into(),
        manifest: "mathcraft_ocr/manifests/models.v2.json".into(),
        package: models::UPSTREAM_PACKAGE.into(),
        commit: models::UPSTREAM_COMMIT.into(),
    }
}

/// `pack.json` against the crate's manifest; returns `path -> (sha256, size)`.
fn check_manifest(m: &PackManifest) -> ServiceResult<BTreeMap<String, (String, u64)>> {
    if m.format != PACK_FORMAT {
        return Err(ServiceError::pack(format!("unsupported model pack format {} (this VisualTeX reads format {PACK_FORMAT})", m.format)));
    }
    let expected = expected_files();
    let mut listed = BTreeMap::new();
    for model in &m.models {
        if models::spec(&model.id).is_none() {
            return Err(ServiceError::pack(format!("the pack contains an unknown model {:?}", model.id)));
        }
        for f in &model.files {
            let path = format!("{}/{}", model.id, f.path);
            let Some(&sha) = expected.get(&path) else {
                return Err(ServiceError::pack(format!("the pack lists an unexpected file {path}")));
            };
            if !f.sha256.eq_ignore_ascii_case(sha) {
                return Err(ServiceError::pack(format!("{path} in the pack is not the model file this VisualTeX expects (different SHA-256; pack for another model version?)")));
            }
            if listed.insert(path.clone(), (sha.to_string(), f.size)).is_some() {
                return Err(ServiceError::pack(format!("the pack lists {path} twice")));
            }
        }
    }
    if let Some(path) = expected.keys().find(|p| !listed.contains_key(*p)) {
        return Err(ServiceError::pack(format!("the pack does not contain {path}")));
    }
    Ok(listed)
}

/// Copies into a SHA-256 while writing.
struct HashingWriter<W: Write> {
    inner: W,
    hasher: Sha256,
    written: u64,
}

impl<W: Write> Write for HashingWriter<W> {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        let n = self.inner.write(buf)?;
        self.hasher.update(&buf[..n]);
        self.written += n as u64;
        Ok(n)
    }

    fn flush(&mut self) -> io::Result<()> {
        self.inner.flush()
    }
}

/// A temporary folder removed on drop unless kept.
struct TempDir(Option<PathBuf>);

impl TempDir {
    fn path(&self) -> &Path {
        self.0.as_deref().expect("temp dir")
    }

    fn keep(mut self) -> PathBuf {
        self.0.take().expect("temp dir")
    }
}

impl Drop for TempDir {
    fn drop(&mut self) {
        if let Some(p) = self.0.take() {
            let _ = legacy::remove_tree(&p);
        }
    }
}

fn unique_suffix() -> String {
    let nanos = SystemTime::now().duration_since(UNIX_EPOCH).map(|d| d.as_nanos()).unwrap_or(0);
    format!("{}-{nanos}", std::process::id())
}

/// `models_root`'s parent and folder name.
fn split_root(models_root: &Path) -> ServiceResult<(PathBuf, String)> {
    let name = models_root.file_name().and_then(|n| n.to_str()).filter(|n| !n.is_empty());
    let parent = models_root.parent().filter(|p| !p.as_os_str().is_empty());
    match (parent, name) {
        (Some(p), Some(n)) => Ok((p.to_path_buf(), n.to_string())),
        _ => Err(ServiceError::io(models_root.display(), "not a usable models folder")),
    }
}

/// Leftovers of interrupted installs/removals next to `models_root` (`.<name>.installing-*`,
/// `.<name>.old-*`, `.<name>.removing-*`).
fn remove_stale(parent: &Path, name: &str) {
    let Ok(entries) = fs::read_dir(parent) else { return };
    let prefixes = [format!(".{name}.installing-"), format!(".{name}.old-"), format!(".{name}.removing-")];
    for entry in entries.flatten() {
        let file_name = entry.file_name().to_string_lossy().to_string();
        if prefixes.iter().any(|p| file_name.starts_with(p.as_str())) {
            let _ = legacy::remove_tree(&entry.path());
        }
    }
}

fn is_link(path: &Path) -> bool {
    fs::symlink_metadata(path).is_ok_and(|m| legacy::is_link(&m))
}

/// Installs the pack at `zip_path` into `models_root` (see the module doc): extract into a temp
/// folder next to `models_root`, check every file, write `pack.json`, then swap the folder in
/// (an older install is replaced; on failure it stays as it was). Unload the engine first.
pub fn install_pack(zip_path: &Path, models_root: &Path) -> ServiceResult<PackInfo> {
    let (parent, name) = split_root(models_root)?;
    if is_link(models_root) {
        return Err(ServiceError::io(models_root.display(), "the models folder is a link; refusing to replace it"));
    }
    let file = File::open(zip_path).map_err(|e| ServiceError::io(format!("cannot open the model pack {}", zip_path.display()), e))?;
    let mut archive = zip::ZipArchive::new(io::BufReader::new(file))
        .map_err(|e| ServiceError::pack(format!("{} is not a valid zip file: {e}", zip_path.display())))?;

    let manifest_bytes = {
        let mut entry = archive
            .by_name(PACK_MANIFEST_FILE)
            .map_err(|_| ServiceError::pack(format!("{} is not a VisualTeX OCR model pack (no {PACK_MANIFEST_FILE})", zip_path.display())))?;
        let mut bytes = Vec::new();
        entry.by_ref().take(1 << 20).read_to_end(&mut bytes).map_err(|e| ServiceError::pack(format!("cannot read {PACK_MANIFEST_FILE}: {e}")))?;
        bytes
    };
    let manifest: PackManifest =
        serde_json::from_slice(&manifest_bytes).map_err(|e| ServiceError::pack(format!("{PACK_MANIFEST_FILE} is not valid: {e}")))?;
    let listed = check_manifest(&manifest)?;
    let model_dirs: BTreeSet<&str> = MODELS.iter().map(|m| m.id).collect();

    fs::create_dir_all(&parent).map_err(|e| ServiceError::io(format!("cannot create {}", parent.display()), e))?;
    remove_stale(&parent, &name);
    let temp_path = parent.join(format!(".{name}.installing-{}", unique_suffix()));
    fs::create_dir(&temp_path).map_err(|e| ServiceError::io(format!("cannot create {}", temp_path.display()), e))?;
    let temp = TempDir(Some(temp_path));
    for id in &model_dirs {
        fs::create_dir(temp.path().join(id)).map_err(|e| ServiceError::io(temp.path().display(), e))?;
    }

    let mut seen = BTreeSet::new();
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i).map_err(|e| ServiceError::pack(format!("damaged zip entry {i}: {e}")))?;
        let entry_name = entry.name().to_string();
        if entry_name == PACK_MANIFEST_FILE {
            continue;
        }
        if entry.is_dir() {
            if model_dirs.contains(entry_name.trim_end_matches('/')) {
                continue;
            }
            return Err(ServiceError::pack(format!("unexpected folder in the pack: {entry_name}")));
        }
        let Some((sha, size)) = listed.get(&entry_name) else {
            return Err(ServiceError::pack(format!("unexpected file in the pack: {entry_name}")));
        };
        if !seen.insert(entry_name.clone()) {
            return Err(ServiceError::pack(format!("{entry_name} appears twice in the pack")));
        }
        // The name equals a known `<model-id>/<file>`, so it cannot leave the folder.
        let dest = temp.path().join(&entry_name);
        let out = File::create(&dest).map_err(|e| ServiceError::io(format!("cannot create {}", dest.display()), e))?;
        let mut writer = HashingWriter { inner: io::BufWriter::new(out), hasher: Sha256::new(), written: 0 };
        io::copy(&mut entry.by_ref().take(size + 1), &mut writer).map_err(|e| ServiceError::pack(format!("cannot extract {entry_name}: {e}")))?;
        let digest = hex(&writer.hasher.finalize_reset());
        let file = writer.inner.into_inner().map_err(|e| ServiceError::io(dest.display(), e.error().to_string()))?;
        file.sync_all().map_err(|e| ServiceError::io(dest.display(), e))?;
        if writer.written > *size {
            return Err(ServiceError::pack(format!("{entry_name} is damaged (larger than the expected {size} bytes)")));
        }
        if writer.written < *size {
            return Err(ServiceError::pack(format!("{entry_name} is damaged ({} bytes, expected {size})", writer.written)));
        }
        if digest != *sha {
            return Err(ServiceError::pack(format!("{entry_name} is damaged (SHA-256 mismatch)")));
        }
    }
    if let Some(path) = listed.keys().find(|p| !seen.contains(*p)) {
        return Err(ServiceError::pack(format!("the pack is missing {path}")));
    }
    let manifest_path = temp.path().join(PACK_MANIFEST_FILE);
    fs::write(&manifest_path, &manifest_bytes).map_err(|e| ServiceError::io(manifest_path.display(), e))?;

    // Swap: old -> .old-*, new -> models_root, then delete the old one.
    let old = if fs::symlink_metadata(models_root).is_ok() {
        let old = parent.join(format!(".{name}.old-{}", unique_suffix()));
        fs::rename(models_root, &old).map_err(|e| {
            ServiceError::io(format!("cannot replace the installed models in {} (are they still in use?)", models_root.display()), e)
        })?;
        Some(old)
    } else {
        None
    };
    if let Err(e) = fs::rename(temp.path(), models_root) {
        if let Some(old) = &old {
            let _ = fs::rename(old, models_root);
        }
        return Err(ServiceError::io(format!("cannot move the new models into {}", models_root.display()), e));
    }
    temp.keep();
    if let Some(old) = old {
        let _ = legacy::remove_tree(&old);
    }
    Ok(PackInfo::from_manifest(models_root, &manifest))
}

/// Checks the installed pack (hashes every file, about 79 MB).
pub fn verify(models_root: &Path) -> PackStatus {
    let installed = fs::symlink_metadata(models_root).is_ok_and(|m| m.is_dir());
    let report = models::verify_model_dir(models_root);
    let mut missing = Vec::new();
    let mut corrupt = Vec::new();
    for m in &report.models {
        missing.extend(m.missing.iter().map(|f| format!("{}/{f}", m.id)));
        corrupt.extend(m.corrupt.iter().map(|f| format!("{}/{f}", m.id)));
    }
    let pack = fs::read(models_root.join(PACK_MANIFEST_FILE))
        .ok()
        .and_then(|b| serde_json::from_slice::<PackManifest>(&b).ok())
        .map(|m| PackInfo::from_manifest(models_root, &m));
    PackStatus { root: models_root.to_path_buf(), installed, ready: report.ready(models::Profile::Mixed), pack, missing, corrupt }
}

/// Deletes the installed pack. `Ok(false)` if there was nothing; refuses folders that do not look
/// like a model pack (no `pack.json` and no model folder) and links. Unload the engine first.
pub fn remove(models_root: &Path) -> ServiceResult<bool> {
    let (parent, name) = split_root(models_root)?;
    remove_stale(&parent, &name);
    let Ok(meta) = fs::symlink_metadata(models_root) else {
        return Ok(false);
    };
    if legacy::is_link(&meta) || !meta.is_dir() {
        return Err(ServiceError::io(models_root.display(), "not a models folder (a link or a file); refusing to delete it"));
    }
    let looks_like_pack = models_root.join(PACK_MANIFEST_FILE).is_file() || MODELS.iter().any(|m| models_root.join(m.id).is_dir());
    if !looks_like_pack {
        return Err(ServiceError::io(models_root.display(), "not a VisualTeX OCR models folder; refusing to delete it"));
    }
    // Rename first so a half-deleted folder never looks installed.
    let doomed = parent.join(format!(".{name}.removing-{}", unique_suffix()));
    fs::rename(models_root, &doomed)
        .map_err(|e| ServiceError::io(format!("cannot remove the models in {} (are they still in use?)", models_root.display()), e))?;
    legacy::remove_tree(&doomed).map_err(|e| ServiceError::io(format!("cannot delete {}", doomed.display()), e))?;
    Ok(true)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn expected_files_cover_the_manifest() {
        let files = expected_files();
        assert_eq!(files.len(), MODELS.iter().map(|m| m.files.len() + 1).sum::<usize>());
        assert!(files.contains_key("mathcraft-text-rec/LICENSE"));
        assert!(files.contains_key("mathcraft-formula-rec-cpu-int8/encoder_model.onnx"));
    }

    #[test]
    fn manifest_rules() {
        let mut m = PackManifest {
            format: 1,
            name: PACK_NAME.into(),
            version: 1,
            upstream: upstream(),
            models: MODELS
                .iter()
                .map(|s| PackModel {
                    id: s.id.into(),
                    version: s.version.into(),
                    files: s
                        .files
                        .iter()
                        .map(|f| PackFile { path: f.0.into(), sha256: f.1.into(), size: 1 })
                        .chain([PackFile { path: "LICENSE".into(), sha256: MODEL_LICENSE_SHA256.into(), size: 1 }])
                        .collect(),
                })
                .collect(),
        };
        assert!(check_manifest(&m).is_ok());
        m.models[2].files.pop();
        assert!(check_manifest(&m).unwrap_err().message.contains("does not contain mathcraft-text-det/LICENSE"));
        m.models[2].files.push(PackFile { path: "extra.bin".into(), sha256: "00".into(), size: 1 });
        assert!(check_manifest(&m).unwrap_err().message.contains("unexpected file mathcraft-text-det/extra.bin"));
        m.models[2].files.pop();
        m.models[2].files.push(PackFile { path: "LICENSE".into(), sha256: "00".into(), size: 1 });
        assert!(check_manifest(&m).unwrap_err().message.contains("different SHA-256"));
        m.format = 2;
        assert!(check_manifest(&m).unwrap_err().message.contains("format 2"));
    }
}

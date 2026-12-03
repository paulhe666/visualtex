//! Model set (spec sections 1.1-1.3): the int8 CPU model ids, their files and the SHA-256 values
//! of upstream's manifest (`mathcraft_ocr/manifests/models.v2.json`, MathCraft-Models release
//! v2.0.0), and a verifier for a models folder.
//!
//! Layout on disk is upstream's cache layout (`MATHCRAFT_HOME`): `<root>/<model-id>/<file>`. Each
//! release zip holds one top-level folder named after the model id, so unpacking the four zips
//! into `<root>` gives exactly this layout (the unlisted `LICENSE` file in each zip is ignored, as
//! upstream does). VisualTeX ships the four folders as one model pack (`service::pack`); the engine
//! itself never downloads.
//!
//! Verification follows `cache.model_file_valid`: a file is valid when it is a regular file, not
//! a symlink, resolves inside its model folder, and its SHA-256 equals the manifest value.

use std::fs::File;
use std::io::Read;
use std::path::{Path, PathBuf};

use sha2::{Digest, Sha256};

pub const FORMULA_DET_ID: &str = "mathcraft-formula-det-cpu-int8";
pub const FORMULA_REC_ID: &str = "mathcraft-formula-rec-cpu-int8";
pub const TEXT_DET_ID: &str = "mathcraft-text-det";
pub const TEXT_REC_ID: &str = "mathcraft-text-rec";

/// One manifest entry: id, manifest version, files `(relative path, sha256)` and upstream's
/// archive URL (informational; the app uses its own mirror of the same zips).
#[derive(Clone, Copy, Debug)]
pub struct ModelSpec {
    pub id: &'static str,
    pub version: &'static str,
    pub files: &'static [(&'static str, &'static str)],
    pub upstream_url: &'static str,
    /// Size of the release zip in bytes (GitHub release API), for download progress.
    pub zip_bytes: u64,
    /// sha256 of the release zip (the release's `SHA256SUMS.txt`; upstream never checks it).
    pub zip_sha256: &'static str,
}

/// Upstream release the manifest values come from (`models.v2.json`).
pub const UPSTREAM_RELEASE: &str = "v2.0.0";
/// `mathcraft_ocr` version and MathCraft-Models commit the port follows.
pub const UPSTREAM_PACKAGE: &str = "mathcraft_ocr 0.3.4";
pub const UPSTREAM_COMMIT: &str = "046063f";

/// Every release zip also holds a `LICENSE` file (MIT, "Copyright (c) 2026 MathCraft"), not
/// listed in upstream's manifest; all four are this file. VisualTeX's model pack keeps them.
pub const MODEL_LICENSE_FILE: &str = "LICENSE";
pub const MODEL_LICENSE_SHA256: &str = "33a2f383e04675c9acc27601fb77da5e6eaec1b5488b0debc31446fca22c27e5";

/// The four models of the int8 CPU set, in upstream's "mixed" profile order.
pub const MODELS: [ModelSpec; 4] = [
    ModelSpec {
        id: FORMULA_DET_ID,
        version: "2",
        files: &[("mathcraft-mfd.onnx", "07c8064ec12c1c5da12804590c0028abe4371371067a597b5670877ad94e5153")],
        upstream_url: "https://github.com/SakuraMathcraft/MathCraft-Models/releases/download/v2.0.0/mathcraft-formula-det-cpu-int8.zip",
        zip_bytes: 20_538_211,
        zip_sha256: "c5e2316d7d4145e48deee6dd54e19e76c73b4b3f6f048731ffab4551d224f8af",
    },
    ModelSpec {
        id: FORMULA_REC_ID,
        version: "2",
        files: &[
            ("config.json", "cc60b5e3fa221c49086147e82583b3bf62a62917bddf38decfccf7ccfdb1e53b"),
            ("decoder_cross_kv_model.onnx", "3e5f935d85d26d15dd4b37a291b791be2aee02ff7af354725b6d477e04691246"),
            ("decoder_with_past_model.onnx", "3bbd0d8a06a2878cf69938b6361c75b28351ee3f652049a29f3f905d41232a5e"),
            ("encoder_model.onnx", "2bfd48cda1658be91c5cb153ed9bc33c656dd457dd4a78ef311242fb0cb9f7b8"),
            ("generation_config.json", "cbea88288d5576a9655ad04e2456768544be22273a1c5ca160e0d16384639b4f"),
            ("preprocessor_config.json", "36a945a7cc645688b9ef64dabae16979cf5f7c1c448569cc306694edc0598b9b"),
            ("special_tokens_map.json", "8c785abebea9ae3257b61681b4e6fd8365ceafde980c21970d001e834cf10835"),
            ("tokenizer.json", "3e2ab757277d22639bec28c9d7972e352d3d1dba223051fa674002dc5ab64df3"),
            ("tokenizer_config.json", "7ffff31747c73b1a462b766abfc128e03f669e5b8452fe6e175b1430a078ac8d"),
        ],
        upstream_url: "https://github.com/SakuraMathcraft/MathCraft-Models/releases/download/v2.0.0/mathcraft-formula-rec-cpu-int8.zip",
        zip_bytes: 24_394_927,
        zip_sha256: "52d09f6a0fcbe6ec8c31beb5c341d05084a0c27374739316ecf21031ec0401ae",
    },
    ModelSpec {
        id: TEXT_DET_ID,
        version: "1",
        files: &[("ppocrv5_mobile_det.onnx", "1eb7b4f7ab657ebd1c66d5f79bca7497f29768a2e3c15e52daecbba1a8e4a039")],
        upstream_url: "https://github.com/SakuraMathcraft/MathCraft-Models/releases/download/v2.0.0/mathcraft-text-det.zip",
        zip_bytes: 4_534_574,
        zip_sha256: "c097264cb682b118f84e26925b6e5e07a80bdcd730b6a51eed9fd0bb503023a4",
    },
    ModelSpec {
        id: TEXT_REC_ID,
        version: "1",
        files: &[
            ("ppocrv5_keys.txt", "1ea29636956177e400af712d9782e7693f3fb25f98617bed10479d2965a836fd"),
            ("ppocrv5_mobile_rec.onnx", "243a0f06d826761323e9045e9b113ab2c191c3aa50565585e628300b8eda0224"),
        ],
        upstream_url: "https://github.com/SakuraMathcraft/MathCraft-Models/releases/download/v2.0.0/mathcraft-text-rec.zip",
        zip_bytes: 14_103_578,
        zip_sha256: "f3020ee6fbc5ed892069257741adbd689baae2c7c5137e5c91c7f9df07cba307",
    },
];

/// The recognition profiles (upstream `PROFILE_MODEL_IDS`; the "text" profile is not used by
/// VisualTeX).
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Profile {
    /// Formula recogniser only (`recognize_formula`).
    Formula,
    /// All four models (`recognize_mixed`).
    Mixed,
}

impl Profile {
    pub fn model_ids(self) -> &'static [&'static str] {
        match self {
            Profile::Formula => &[FORMULA_REC_ID],
            Profile::Mixed => &[FORMULA_DET_ID, FORMULA_REC_ID, TEXT_DET_ID, TEXT_REC_ID],
        }
    }

    pub fn name(self) -> &'static str {
        match self {
            Profile::Formula => "formula",
            Profile::Mixed => "mixed",
        }
    }
}

pub fn spec(id: &str) -> Option<&'static ModelSpec> {
    MODELS.iter().find(|m| m.id == id)
}

/// State of one model folder (upstream `ModelCacheState`, with the bad files split into missing
/// and corrupt so the app can tell "not downloaded" from "damaged").
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ModelStatus {
    pub id: &'static str,
    pub dir: PathBuf,
    /// The model folder exists.
    pub exists: bool,
    /// Manifest files that do not exist.
    pub missing: Vec<&'static str>,
    /// Manifest files that exist but fail the check (wrong hash, symlink, not a regular file,
    /// outside the folder, unreadable).
    pub corrupt: Vec<&'static str>,
}

impl ModelStatus {
    /// Upstream `complete`: the folder exists and every file is valid.
    pub fn complete(&self) -> bool {
        self.exists && self.missing.is_empty() && self.corrupt.is_empty()
    }
}

/// Result of [`verify_model_dir`]: one status per model, in [`MODELS`] order.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ModelReport {
    pub root: PathBuf,
    pub models: Vec<ModelStatus>,
}

impl ModelReport {
    pub fn get(&self, id: &str) -> Option<&ModelStatus> {
        self.models.iter().find(|m| m.id == id)
    }

    /// Every model the profile needs is complete.
    pub fn ready(&self, profile: Profile) -> bool {
        profile.model_ids().iter().all(|id| self.get(id).is_some_and(ModelStatus::complete))
    }

    /// Ids of the models that are not complete.
    pub fn incomplete(&self) -> Vec<&'static str> {
        self.models.iter().filter(|m| !m.complete()).map(|m| m.id).collect()
    }
}

/// Checks all four models under `root` (hashes every file: about 79 MB).
pub fn verify_model_dir(root: impl AsRef<Path>) -> ModelReport {
    let root = root.as_ref();
    ModelReport { root: root.to_path_buf(), models: MODELS.iter().map(|m| verify_model(root, m)).collect() }
}

/// Checks only the models of one profile (the formula profile hashes 33 MB instead of 79 MB).
pub fn verify_profile(root: impl AsRef<Path>, profile: Profile) -> ModelReport {
    let root = root.as_ref();
    let models = MODELS.iter().filter(|m| profile.model_ids().contains(&m.id)).map(|m| verify_model(root, m)).collect();
    ModelReport { root: root.to_path_buf(), models }
}

/// Upstream `inspect_model_cache` for one model.
pub fn verify_model(root: &Path, spec: &ModelSpec) -> ModelStatus {
    let dir = root.join(spec.id);
    let exists = dir.is_dir();
    let mut status = ModelStatus { id: spec.id, dir: dir.clone(), exists, missing: Vec::new(), corrupt: Vec::new() };
    if !exists {
        status.missing = spec.files.iter().map(|f| f.0).collect();
        return status;
    }
    for &(name, sha) in spec.files {
        match file_state(&dir, name, sha) {
            FileState::Valid => {}
            FileState::Missing => status.missing.push(name),
            FileState::Corrupt => status.corrupt.push(name),
        }
    }
    status
}

enum FileState {
    Valid,
    Missing,
    Corrupt,
}

fn file_state(dir: &Path, name: &str, sha: &str) -> FileState {
    let path = dir.join(name);
    let Ok(meta) = std::fs::symlink_metadata(&path) else {
        return FileState::Missing;
    };
    if meta.file_type().is_symlink() || !meta.is_file() {
        return FileState::Corrupt;
    }
    // `resolve(strict=True).is_relative_to(root.resolve())`: catches a folder that is itself
    // reached through a link to somewhere else only partially; a plain file in place passes.
    match (path.canonicalize(), dir.canonicalize()) {
        (Ok(file), Ok(root)) if file.starts_with(&root) => {}
        _ => return FileState::Corrupt,
    }
    match sha256_file(&path) {
        Ok(digest) if digest == sha => FileState::Valid,
        _ => FileState::Corrupt,
    }
}

/// Lower-case hex SHA-256 of a file, read in 1 MiB blocks like upstream.
pub fn sha256_file(path: &Path) -> std::io::Result<String> {
    let mut file = File::open(path)?;
    let mut hasher = Sha256::new();
    let mut buf = vec![0u8; 1 << 20];
    loop {
        let n = file.read(&mut buf)?;
        if n == 0 {
            break;
        }
        hasher.update(&buf[..n]);
    }
    Ok(hasher.finalize().iter().map(|b| format!("{b:02x}")).collect())
}

/// Upstream's default user models folder (`cache.resolve_user_models_dir(None)`): `$MATHCRAFT_HOME`
/// if set, else `%APPDATA%\MathCraft\models` on Windows, `~/Library/Application Support/
/// LaTeXSnipper/MathCraft/models` on macOS, `${XDG_DATA_HOME:-~/.local/share}/LaTeXSnipper/
/// MathCraft/models` elsewhere. Only for tools and tests; the app passes its own folder.
pub fn upstream_user_models_dir() -> Option<PathBuf> {
    let env = |k: &str| std::env::var_os(k).filter(|v| !v.to_string_lossy().trim().is_empty()).map(PathBuf::from);
    if let Some(home) = env("MATHCRAFT_HOME") {
        return Some(home);
    }
    let home = env("HOME").or_else(|| env("USERPROFILE"));
    if cfg!(windows) {
        let base = env("APPDATA").or_else(|| home.map(|h| h.join("AppData/Roaming")))?;
        Some(base.join("MathCraft/models"))
    } else if cfg!(target_os = "macos") {
        Some(home?.join("Library/Application Support/LaTeXSnipper/MathCraft/models"))
    } else {
        let base = env("XDG_DATA_HOME").or_else(|| home.map(|h| h.join(".local/share")))?;
        Some(base.join("LaTeXSnipper/MathCraft/models"))
    }
}

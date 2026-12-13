//! In-app updates (macOS). The manifest, the download and the checks are shared with Windows
//! (shared/visualtex-backend/src/updater_common.rs); this is the macOS part.
//!
//! The update is the release's disk image, downloaded into VisualTeX's cache folder
//! (~/Library/Caches/com.visualtex.studio/updates). The installation: the image checked again and mounted (hidden,
//! read-only); the app in it copied beside the running one (the same folder, so that the two can be exchanged);
//! the copy's code signature checked against the running app's designated requirement (the same signing identity,
//! the same bundle identifier) and its version against the manifest's; then the two exchanged in one step
//! (renamex_np RENAME_SWAP: the app's path is never empty). VisualTeX quits; a small shell process waits for it,
//! deletes the old copy and opens the new one, which updates the input method and the Office add-ins as any new
//! version does when it starts.
//!
//! VisualTeX can only replace itself where it may write: in a folder this account may not change, or when macOS
//! runs it from a temporary place (App Translocation: started from the downloaded disk image or from a quarantined
//! folder), the installation says so and the new version comes from the website.

#[path = "../../../shared/visualtex-backend/src/updater_common.rs"]
pub mod common;

use std::ffi::CString;
use std::fs::{self, File};
use std::os::unix::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use tauri::{AppHandle, Manager};

pub use common::UpdaterState;
use common::{InstallStart, Offer};

/// whose manifest this build reads (updates/macos/latest.json)
const PLATFORM: &str = "macos";
/// The release key's public half, as `tauri signer generate` writes it (<key>.pub); the same key as Windows'.
const RELEASE_PUBLIC_KEY: &str = include_str!("../update-public-key.txt");
/// The new app's name beside the running one while it is checked; after the exchange the old app's, until the
/// shell process deletes it.
const STAGING_NAME: &str = ".VisualTeX-update.app";

fn target() -> &'static str {
    if cfg!(target_arch = "x86_64") {
        "macos-x86_64"
    } else {
        "macos-aarch64"
    }
}

fn updates_dir(app: &AppHandle) -> Result<PathBuf, String> {
    app.path()
        .app_cache_dir()
        .map(|dir| dir.join("updates"))
        .map_err(|error| format!("VisualTeX could not find its cache folder: {error}"))
}

fn open_held(path: &Path) -> Result<File, String> {
    File::open(path).map_err(|error| format!("Unable to open the downloaded update: {error}"))
}

fn available_space_bytes(path: &Path) -> Option<u64> {
    let path = CString::new(path.as_os_str().as_encoded_bytes()).ok()?;
    let mut stats: libc::statvfs = unsafe { std::mem::zeroed() };
    if unsafe { libc::statvfs(path.as_ptr(), &mut stats) } != 0 {
        return None;
    }
    Some(stats.f_bavail as u64 * stats.f_frsize as u64)
}

/// ~/Library/Logs/com.visualtex.studio/updater.log
fn log(message: String) {
    use std::io::Write;
    let Some(home) = std::env::var_os("HOME").map(PathBuf::from) else {
        return;
    };
    let folder = home.join("Library/Logs/com.visualtex.studio");
    let _ = fs::create_dir_all(&folder);
    let path = folder.join("updater.log");
    if fs::metadata(&path).is_ok_and(|metadata| metadata.len() > 256 * 1024) {
        let _ = fs::remove_file(&path);
    }
    let millis = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|elapsed| elapsed.as_millis())
        .unwrap_or_default();
    if let Ok(mut file) = fs::OpenOptions::new().create(true).append(true).open(path) {
        let _ = writeln!(file, "epochMs={millis} {message}");
    }
}

/// FORCE is Windows' (install although Office programs run): here no program has to close first, the add-ins are
/// updated by the new version when Word and PowerPoint allow it.
#[tauri::command]
pub async fn install_update(app: AppHandle, force: bool) -> Result<InstallStart, String> {
    let _ = force;
    let offer = common::ready_offer(&app)?;
    let task_app = app.clone();
    tauri::async_runtime::spawn_blocking(move || install(&task_app, &offer))
        .await
        .map_err(|error| format!("The installation stopped: {error}"))??;
    Ok(InstallStart {
        started: true,
        running_apps: Vec::new(),
    })
}

fn install(app: &AppHandle, offer: &Offer) -> Result<(), String> {
    let bundle = running_bundle()?;
    replaceable(&bundle)?;
    let (image, held) = common::recheck_installer(app, offer)?;
    drop(held);
    let staging = bundle.with_file_name(STAGING_NAME);
    remove_bundle(&staging)?;
    let prepared = copy_out_of_image(&image, &staging).and_then(|()| check_new_app(&staging, &bundle, &offer.version));
    if let Err(error) = prepared {
        let _ = remove_bundle(&staging);
        log(format!("update {}: {error}", offer.version));
        return Err(error);
    }
    let pending = common::note_pending(app, offer)?;
    if let Err(error) = swap(&staging, &bundle) {
        let _ = fs::remove_file(&pending);
        let _ = remove_bundle(&staging);
        log(format!("update {}: {error}", offer.version));
        return Err(error);
    }
    // The new app is in place (the old one under the staging name). Should the shell process not start, the new
    // version opens the next time the user starts VisualTeX.
    if let Err(error) = open_after_quit(&bundle, &staging) {
        log(format!("update {}: VisualTeX will not start again by itself: {error}", offer.version));
    }
    common::quit_for_installation(app, offer);
    Ok(())
}

/// The running app's bundle: …/VisualTeX.app/Contents/MacOS/visualtex -> …/VisualTeX.app
fn running_bundle() -> Result<PathBuf, String> {
    let executable =
        std::env::current_exe().map_err(|error| format!("VisualTeX could not find its own program: {error}"))?;
    executable
        .ancestors()
        .find(|path| path.extension().is_some_and(|extension| extension == "app"))
        .map(Path::to_path_buf)
        .ok_or_else(|| format!("VisualTeX does not run from an app bundle ({}).", executable.display()))
}

/// Where VisualTeX runs, it may put another app in its place.
fn replaceable(bundle: &Path) -> Result<(), String> {
    let text = bundle.to_string_lossy();
    if text.contains("/AppTranslocation/") || text.starts_with("/Volumes/") {
        return Err("VisualTeX runs from a temporary place (it was not moved into Applications), so it cannot \
                    replace itself. Move VisualTeX to Applications, or install the new version from the website."
            .to_string());
    }
    let parent = bundle
        .parent()
        .ok_or_else(|| format!("VisualTeX has no folder ({}).", bundle.display()))?;
    let folder = CString::new(parent.as_os_str().as_encoded_bytes()).map_err(|error| error.to_string())?;
    if unsafe { libc::access(folder.as_ptr(), libc::W_OK) } != 0 {
        return Err(format!(
            "This account may not change {}, so VisualTeX cannot replace itself. Install the new version from the \
             website.",
            parent.display()
        ));
    }
    Ok(())
}

fn run(program: &str, args: &[&std::ffi::OsStr]) -> Result<String, String> {
    let output = Command::new(program)
        .args(args)
        .stdin(Stdio::null())
        .output()
        .map_err(|error| format!("{program}: {error}"))?;
    let text = format!(
        "{}{}",
        String::from_utf8_lossy(&output.stdout),
        String::from_utf8_lossy(&output.stderr)
    );
    if output.status.success() {
        Ok(text)
    } else {
        Err(format!("{program} failed ({}): {}", output.status, text.trim()))
    }
}

/// The app in the disk image IMAGE, copied to STAGING (ditto keeps the signature and attributes).
fn copy_out_of_image(image: &Path, staging: &Path) -> Result<(), String> {
    let mount = std::env::temp_dir().join(format!("visualtex-update-{}", std::process::id()));
    if mount.exists() {
        let _ = run("/usr/bin/hdiutil", &["detach".as_ref(), mount.as_os_str(), "-force".as_ref()]);
    }
    fs::create_dir_all(&mount).map_err(|error| format!("{}: {error}", mount.display()))?;
    run(
        "/usr/bin/hdiutil",
        &[
            "attach".as_ref(),
            image.as_os_str(),
            "-nobrowse".as_ref(),
            "-readonly".as_ref(),
            "-noautoopen".as_ref(),
            "-noverify".as_ref(),
            "-mountpoint".as_ref(),
            mount.as_os_str(),
        ],
    )
    .map_err(|error| format!("The downloaded disk image does not open: {error}"))?;
    let copied = (|| {
        let app = fs::read_dir(&mount)
            .map_err(|error| format!("{}: {error}", mount.display()))?
            .flatten()
            .map(|entry| entry.path())
            .find(|path| {
                path.extension().is_some_and(|extension| extension == "app")
                    && fs::symlink_metadata(path).is_ok_and(|metadata| metadata.is_dir())
            })
            .ok_or_else(|| "The downloaded disk image holds no app.".to_string())?;
        run("/usr/bin/ditto", &[app.as_os_str(), staging.as_os_str()])
            .map(|_| ())
            .map_err(|error| format!("Unable to copy the new version: {error}"))
    })();
    let _ = run("/usr/bin/hdiutil", &["detach".as_ref(), mount.as_os_str(), "-force".as_ref()]);
    let _ = fs::remove_dir(&mount);
    copied
}

/// The copy is the version the manifest offers, intact, and signed as the running app is: the running app's
/// designated requirement (bundle identifier and signing certificate) holds for it.
fn check_new_app(staging: &Path, bundle: &Path, version: &str) -> Result<(), String> {
    run(
        "/usr/bin/codesign",
        &["--verify".as_ref(), "--deep".as_ref(), "--strict".as_ref(), staging.as_os_str()],
    )
    .map_err(|error| format!("The new version's code signature is not intact: {error}"))?;
    let shown = run("/usr/bin/codesign", &["-d".as_ref(), "-r-".as_ref(), bundle.as_os_str()])
        .map_err(|error| format!("VisualTeX could not read its own signature: {error}"))?;
    let requirement = shown
        .lines()
        .find_map(|line| line.trim().strip_prefix("designated => "))
        .ok_or_else(|| "VisualTeX could not read its own designated requirement.".to_string())?;
    let literal = format!("={requirement}");
    run(
        "/usr/bin/codesign",
        &["--verify".as_ref(), "--test-requirement".as_ref(), literal.as_ref(), staging.as_os_str()],
    )
    .map_err(|_| {
        "The new version is signed differently from this copy of VisualTeX (a test or self-built copy cannot be \
         updated in the app). Install the new version from the website."
            .to_string()
    })?;
    let plist = staging.join("Contents/Info.plist");
    let found = run(
        "/usr/libexec/PlistBuddy",
        &["-c".as_ref(), "Print :CFBundleShortVersionString".as_ref(), plist.as_os_str()],
    )?;
    if found.trim() != version {
        return Err(format!("The downloaded app is version {}, not {version}.", found.trim()));
    }
    // (an app VisualTeX downloads itself carries no quarantine mark; one that slipped in would stop its start)
    let _ = run(
        "/usr/bin/xattr",
        &["-dr".as_ref(), "com.apple.quarantine".as_ref(), staging.as_os_str()],
    );
    Ok(())
}

/// STAGING and BUNDLE exchanged in one step; a volume that cannot exchange takes two renames.
fn swap(staging: &Path, bundle: &Path) -> Result<(), String> {
    let from = CString::new(staging.as_os_str().as_encoded_bytes()).map_err(|error| error.to_string())?;
    let to = CString::new(bundle.as_os_str().as_encoded_bytes()).map_err(|error| error.to_string())?;
    if unsafe { libc::renamex_np(from.as_ptr(), to.as_ptr(), libc::RENAME_SWAP) } == 0 {
        return Ok(());
    }
    let error = std::io::Error::last_os_error();
    let old = bundle.with_file_name(".VisualTeX-old.app");
    let _ = remove_bundle(&old);
    fs::rename(bundle, &old).map_err(|rename| format!("Unable to replace VisualTeX: {error}; {rename}"))?;
    if let Err(rename) = fs::rename(staging, bundle) {
        let _ = fs::rename(&old, bundle);
        return Err(format!("Unable to replace VisualTeX: {rename}"));
    }
    fs::rename(&old, staging).map_err(|rename| format!("{}: {rename}", staging.display()))
}

fn remove_bundle(path: &Path) -> Result<(), String> {
    match fs::symlink_metadata(path) {
        Err(_) => Ok(()),
        Ok(metadata) if metadata.is_dir() => {
            fs::remove_dir_all(path).map_err(|error| format!("Unable to remove {}: {error}", path.display()))
        }
        Ok(_) => fs::remove_file(path).map_err(|error| format!("Unable to remove {}: {error}", path.display())),
    }
}

/// A shell process, in a process group of its own, that waits up to a minute for this one to end, deletes the
/// old app and opens the new one.
fn open_after_quit(bundle: &Path, old: &Path) -> Result<(), String> {
    const SCRIPT: &str = r#"pid="$1"; old="$2"; app="$3"
i=0
while /bin/kill -0 "$pid" 2>/dev/null && [ "$i" -lt 600 ]; do /bin/sleep 0.1; i=$((i + 1)); done
/bin/rm -rf "$old"
/usr/bin/open "$app""#;
    Command::new("/bin/sh")
        .arg("-c")
        .arg(SCRIPT)
        .arg("visualtex-update")
        .arg(std::process::id().to_string())
        .arg(old)
        .arg(bundle)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .process_group(0)
        .spawn()
        .map(|_| ())
        .map_err(|error| error.to_string())
}

/// At start: what the last update did (the exchange is one step, so an update stopped midway leaves the old
/// version), the updates folder tidied, and an old copy the shell process did not delete deleted.
pub fn start(app: &AppHandle) {
    common::settle_at_start(app, false);
    if let Ok(bundle) = running_bundle() {
        let staging = bundle.with_file_name(STAGING_NAME);
        if staging.exists() {
            std::thread::spawn(move || {
                let _ = remove_bundle(&staging);
            });
        }
    }
}

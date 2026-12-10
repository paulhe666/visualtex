//! In-app updates (Windows). The manifest, the download and the checks are shared with macOS
//! (shared/visualtex-backend/src/updater_common.rs); this is the Windows part.
//!
//! The installer is downloaded into the install folder's updates\. Before it runs it is checked again while held
//! open against writes; updates\pending.json notes the update; the installer starts with /UPDATE /P /R (no
//! questions, the parts installed last time, VisualTeX started again at the end) and VisualTeX quits. The next
//! start deletes updates\ when the new version runs, or reports that the update did not finish and keeps the
//! checked installer for another try.

#[path = "../../../shared/visualtex-backend/src/updater_common.rs"]
pub mod common;

use std::collections::HashSet;
use std::fs::{File, OpenOptions};
use std::path::{Path, PathBuf};
use tauri::AppHandle;

pub use common::UpdaterState;
use common::InstallStart;

/// whose manifest this build reads (updates/windows/latest.json)
const PLATFORM: &str = "windows";
/// The release key's public half, as `tauri signer generate` writes it (<key>.pub).
const RELEASE_PUBLIC_KEY: &str = include_str!("../update-public-key.txt");
const UPDATES_FOLDER: &str = "updates";
/// the installer writes it before the files and renames it after them (hooks.nsh VisualTeXOpenFileList)
const UNFINISHED_LIST: &str = "installed-files.new.txt";

/// Microsoft Office programs the installer asks to close before it replaces the add-ins
/// (scripts/office_process_guard.ps1), with the names shown to the user
const MICROSOFT_OFFICE_PROCESSES: [(&str, &str); 9] = [
    ("winword.exe", "Word"),
    ("powerpnt.exe", "PowerPoint"),
    ("excel.exe", "Excel"),
    ("outlook.exe", "Outlook"),
    ("onenote.exe", "OneNote"),
    ("msaccess.exe", "Access"),
    ("mspub.exe", "Publisher"),
    ("visio.exe", "Visio"),
    ("winproj.exe", "Project"),
];
/// WPS Office programs that load the add-ins
const WPS_PROCESSES: [&str; 3] = ["wps.exe", "wpp.exe", "et.exe"];

/// The installer this build updates from (the no-OCR builds' old target names the same one).
fn target() -> &'static str {
    "windows-x86_64"
}

fn install_dir() -> Result<PathBuf, String> {
    std::env::current_exe()
        .ok()
        .and_then(|executable| executable.parent().map(Path::to_path_buf))
        .ok_or_else(|| "VisualTeX could not find its install folder.".to_string())
}

fn updates_dir(_app: &AppHandle) -> Result<PathBuf, String> {
    Ok(install_dir()?.join(UPDATES_FOLDER))
}

/// Opened for reading while no other program can change or delete it.
fn open_held(path: &Path) -> Result<File, String> {
    use std::os::windows::fs::OpenOptionsExt;
    const FILE_SHARE_READ: u32 = 0x1;
    OpenOptions::new()
        .read(true)
        .share_mode(FILE_SHARE_READ)
        .open(path)
        .map_err(|error| format!("Unable to open the downloaded installer: {error}"))
}

fn available_space_bytes(path: &Path) -> Option<u64> {
    crate::process_util::available_space_bytes(path)
}

fn log(message: String) {
    crate::app_lifecycle::append_lifecycle_log(message);
}

#[tauri::command]
pub fn install_update(app: AppHandle, force: bool) -> Result<InstallStart, String> {
    let offer = common::ready_offer(&app)?;
    if !force {
        let running_apps = running_office_apps();
        if !running_apps.is_empty() {
            return Ok(InstallStart {
                started: false,
                running_apps,
            });
        }
    }
    // checked again, and started while still held open against writes
    let (installer, held) = common::recheck_installer(&app, &offer)?;
    let pending = common::note_pending(&app, &offer)?;
    if let Err(error) = start_installer(&installer) {
        let _ = std::fs::remove_file(&pending);
        return Err(error);
    }
    drop(held);
    common::quit_for_installation(&app, &offer);
    Ok(InstallStart {
        started: true,
        running_apps: Vec::new(),
    })
}

/// /UPDATE: overwrite in place, no uninstall first; /P: progress only, no questions; /R: start VisualTeX at
/// the end. Its working folder is not updates\, which the next start deletes.
fn start_installer(installer: &Path) -> Result<(), String> {
    use std::os::windows::process::CommandExt;
    const CREATE_BREAKAWAY_FROM_JOB: u32 = 0x0100_0000;
    let run = |flags: u32| {
        std::process::Command::new(installer)
            .args(["/UPDATE", "/P", "/R"])
            .current_dir(std::env::temp_dir())
            .creation_flags(flags)
            .spawn()
    };
    // a job VisualTeX may run in must not end the installer when VisualTeX quits
    run(CREATE_BREAKAWAY_FROM_JOB)
        .or_else(|_| run(0))
        .map(|_| ())
        .map_err(|error| format!("Unable to start the installer: {error}"))
}

/// The Office programs the installer would ask to close, for the hosts the add-ins are installed for.
fn running_office_apps() -> Vec<String> {
    let (microsoft_office, wps) = crate::office::windows_backend::office_hosts_chosen();
    let running = running_process_names();
    let mut apps = Vec::new();
    if microsoft_office {
        for (process, name) in MICROSOFT_OFFICE_PROCESSES {
            if running.contains(process) {
                apps.push(name.to_string());
            }
        }
    }
    if wps && WPS_PROCESSES.iter().any(|process| running.contains(*process)) {
        apps.push("WPS Office".to_string());
    }
    apps
}

fn running_process_names() -> HashSet<String> {
    use windows::Win32::Foundation::CloseHandle;
    use windows::Win32::System::Diagnostics::ToolHelp::{
        CreateToolhelp32Snapshot, Process32FirstW, Process32NextW, PROCESSENTRY32W, TH32CS_SNAPPROCESS,
    };
    let mut names = HashSet::new();
    unsafe {
        let Ok(snapshot) = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0) else {
            return names;
        };
        let mut entry = PROCESSENTRY32W {
            dwSize: std::mem::size_of::<PROCESSENTRY32W>() as u32,
            ..Default::default()
        };
        let mut more = Process32FirstW(snapshot, &mut entry).is_ok();
        while more {
            let length = entry
                .szExeFile
                .iter()
                .position(|&unit| unit == 0)
                .unwrap_or(entry.szExeFile.len());
            names.insert(String::from_utf16_lossy(&entry.szExeFile[..length]).to_ascii_lowercase());
            more = Process32NextW(snapshot, &mut entry).is_ok();
        }
        let _ = CloseHandle(snapshot);
    }
    names
}

/// At start: what the last update did (it stopped midway when the installer's file list was not renamed), and
/// updates\ tidied.
pub fn start(app: &AppHandle) {
    let stopped_midway = install_dir().is_ok_and(|dir| dir.join(UNFINISHED_LIST).exists());
    common::settle_at_start(app, stopped_midway);
}

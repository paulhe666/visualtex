#![cfg(target_os = "windows")]

use crate::office::platform::{OfficeIntegrationMode, OfficePlatformStatus};
use crate::office::state::OfficePaths;
use crate::office::wps_status::{self, registry_dword, registry_string};
use std::fs;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::Mutex;
use windows::core::HSTRING;
use windows::Win32::System::Registry::{
    RegCloseKey, RegOpenKeyExW, HKEY, HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE, KEY_READ,
    KEY_WOW64_32KEY, KEY_WOW64_64KEY, REG_ROUTINE_FLAGS, REG_SAM_FLAGS, RRF_SUBKEY_WOW6432KEY,
    RRF_SUBKEY_WOW6464KEY,
};

const WORD_VSTO_KEY: &str =
    r"HKLM\Software\Microsoft\Office\Word\Addins\VisualTeX.WordVsto";
const POWERPOINT_VSTO_KEY: &str =
    r"HKLM\Software\Microsoft\Office\PowerPoint\Addins\VisualTeX.PowerPointVsto";
const OLE_LOCAL_SERVER_KEY: &str =
    r"HKLM\Software\Classes\CLSID\{8FF7F5AA-0D60-48D5-ADBD-65A64B4C827B}\LocalServer32";
const OFFICE_MODE_KEY: &str = r"HKCU\Software\VisualTeX\OfficeIntegration";
const APP_LANGUAGE_VALUE: &str = "Language";
const COMPANION_ACTIVE_PORT_VALUE: &str = "CompanionActivePort";
const COMPANION_START_ERROR_VALUE: &str = "CompanionStartError";
const WORD_FORMULA_SHORTCUT_CONFLICTS_VALUE: &str = "WordFormulaShortcutConflicts";
const WORD_USER_PREFERENCES_KEY: &str = r"HKCU\Software\VisualTeX\Word";
const WORD_DEFAULT_NUMBERED_VALUE: &str = "DefaultDisplayEquationNumbered";
const WORD_DEFAULT_NUMBER_FORMAT_VALUE: &str = "DefaultEquationNumberFormat";
const WORD_VSTO_CLSID_KEY: &str =
    r"HKLM\Software\Classes\CLSID\{F1B68342-F9C6-4E7D-A9C6-A2F64C3558A1}\InprocServer32";
const POWERPOINT_VSTO_CLSID_KEY: &str =
    r"HKLM\Software\Classes\CLSID\{7E586D2D-57B0-4D14-AB24-EBA9021A5E6D}\InprocServer32";

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
enum RegistryView {
    Native,
    Registry32,
    Registry64,
}

impl RegistryView {
    fn reg_flag(self) -> Option<&'static str> {
        match self {
            Self::Native => None,
            Self::Registry32 => Some("/reg:32"),
            Self::Registry64 => Some("/reg:64"),
        }
    }

    fn api_flag(self) -> REG_ROUTINE_FLAGS {
        match self {
            Self::Native => REG_ROUTINE_FLAGS(0),
            Self::Registry32 => RRF_SUBKEY_WOW6432KEY,
            Self::Registry64 => RRF_SUBKEY_WOW6464KEY,
        }
    }

    fn access_flag(self) -> REG_SAM_FLAGS {
        match self {
            Self::Native => REG_SAM_FLAGS(0),
            Self::Registry32 => KEY_WOW64_32KEY,
            Self::Registry64 => KEY_WOW64_64KEY,
        }
    }
}
const NATIVE_RENDER_KEY: &str = r"HKLM\Software\VisualTeX\NativeRender";
const WINDOWS_RUN_KEY: &str = r"HKCU\Software\Microsoft\Windows\CurrentVersion\Run";
const WINDOWS_RUN_VALUE: &str = "VisualTeXOffice";
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

fn hidden_command(program: &str) -> Command {
    let mut command = Command::new(program);
    command.creation_flags(CREATE_NO_WINDOW);
    command
}

pub struct WindowsOfficeBackend {
    paths: OfficePaths,
    mode: Mutex<OfficeIntegrationMode>,
}

impl WindowsOfficeBackend {
    pub fn new(paths: OfficePaths) -> Self {
        let mode = read_mode(&paths).unwrap_or_default();
        Self {
            paths,
            mode: Mutex::new(mode),
        }
    }

    pub fn status(&self) -> OfficePlatformStatus {
        let mode = self.mode.lock().map(|value| *value).unwrap_or_default();
        let office_registry_view = resolve_office_registry_view();
        let word_load_enabled = registry_dword_equals_in_view(
            WORD_VSTO_KEY,
            "LoadBehavior",
            3,
            office_registry_view,
        );
        let powerpoint_load_enabled = registry_dword_equals_in_view(
            POWERPOINT_VSTO_KEY,
            "LoadBehavior",
            3,
            office_registry_view,
        );
        let word_files_present =
            registered_addin_file_exists(WORD_VSTO_KEY, office_registry_view);
        let powerpoint_files_present =
            registered_addin_file_exists(POWERPOINT_VSTO_KEY, office_registry_view);
        let word_registry_complete = addin_registry_complete(
            WORD_VSTO_KEY,
            WORD_VSTO_CLSID_KEY,
            "VisualTeX.WordVsto.ThisAddIn",
            office_registry_view,
        );
        let powerpoint_registry_complete = addin_registry_complete(
            POWERPOINT_VSTO_KEY,
            POWERPOINT_VSTO_CLSID_KEY,
            "VisualTeX.PowerPointVsto.ThisAddIn",
            office_registry_view,
        );
        let vsto_word = word_files_present && word_registry_complete && word_load_enabled;
        let vsto_powerpoint =
            powerpoint_files_present && powerpoint_registry_complete && powerpoint_load_enabled;
        let ole_local_server_healthy =
            native_ole_local_server_healthy(office_registry_view);
        let static_install_verified = registry_dword_equals(
            OFFICE_MODE_KEY,
            "FilesAndRegistryVerified",
            1,
        ) && vsto_word
            && vsto_powerpoint
            && ole_local_server_healthy;
        let word_connected = registry_dword_equals(OFFICE_MODE_KEY, "WordConnected", 1);
        let powerpoint_connected =
            registry_dword_equals(OFFICE_MODE_KEY, "PowerPointConnected", 1);
        let connection_verification_attempted = registry_dword_equals(
            OFFICE_MODE_KEY,
            "OfficeConnectionVerificationAttempted",
            1,
        );
        let companion_process_running =
            registry_dword_equals(OFFICE_MODE_KEY, "CompanionProcessRunning", 1);
        let companion_port_listening =
            registry_dword_equals(OFFICE_MODE_KEY, "CompanionPortListening", 1);
        let companion_https_healthy =
            registry_dword_equals(OFFICE_MODE_KEY, "CompanionHttpsHealthy", 1);
        let companion_certificate_matches =
            registry_dword_equals(OFFICE_MODE_KEY, "CompanionCertificateMatches", 1);
        let companion_protocol_matches =
            registry_dword_equals(OFFICE_MODE_KEY, "CompanionProtocolMatches", 1);
        let office_runtime_verified = registry_dword_equals(
            OFFICE_MODE_KEY,
            "OfficeRuntimeVerified",
            1,
        ) && companion_process_running
            && companion_port_listening
            && companion_https_healthy
            && companion_certificate_matches
            && companion_protocol_matches;
        // Only meaningful once the private renderer (which carries MathType's
        // fonts) is installed; its absence is reported by the install checks.
        let mathtype_fonts_problem = registry_string_value(NATIVE_RENDER_KEY, "InstallPath")
            .filter(|root| !root.trim().is_empty())
            .and_then(|root| crate::office::mathtype_fonts::check(Path::new(root.trim())).err());
        let active_backend = if static_install_verified {
            "vsto"
        } else {
            "unavailable-vsto"
        };

        let last_error = if !word_files_present || !powerpoint_files_present {
            Some("One or both native Office add-in assemblies are missing".to_string())
        } else if !word_registry_complete || !powerpoint_registry_complete {
            Some("One or both native Office add-in registry registrations are incomplete".to_string())
        } else if !word_load_enabled || !powerpoint_load_enabled {
            Some("One or both native Office add-ins are not allowed to load (LoadBehavior != 3)".to_string())
        } else if !ole_local_server_healthy {
            Some("The native Formula OLE LocalServer registration is missing or invalid".to_string())
        } else if !office_runtime_verified {
            registry_string_value(OFFICE_MODE_KEY, "LastRuntimeError")
                .filter(|value| !value.trim().is_empty())
                .or_else(|| {
                    Some("Static installation passed, but companion runtime validation is incomplete".to_string())
                })
        } else if !(word_connected && powerpoint_connected) {
            if connection_verification_attempted {
                registry_string_value(OFFICE_MODE_KEY, "LastRuntimeError")
                    .filter(|value| !value.trim().is_empty())
                    .or_else(|| {
                        Some("Word and PowerPoint connection verification did not complete successfully".to_string())
                    })
            } else {
                None
            }
        } else {
            None
        };

        OfficePlatformStatus {
            platform: "windows".to_string(),
            mode,
            active_backend: active_backend.to_string(),
            ole_local_server_healthy,
            static_install_verified,
            word_files_present,
            word_registry_complete,
            word_load_enabled,
            powerpoint_files_present,
            powerpoint_registry_complete,
            powerpoint_load_enabled,
            vsto_word_healthy: vsto_word,
            vsto_powerpoint_healthy: vsto_powerpoint,
            word_connected,
            powerpoint_connected,
            connection_verification_attempted,
            companion_process_running,
            companion_port_listening,
            companion_https_healthy,
            companion_certificate_matches,
            companion_protocol_matches,
            office_runtime_verified,
            current_user_certificate_trusted: windows_certificate_trusted(&self.paths),
            background_start_enabled: registry_value_exists(WINDOWS_RUN_KEY, WINDOWS_RUN_VALUE),
            mathtype_fonts_healthy: mathtype_fonts_problem.is_none(),
            mathtype_fonts_problem,
            last_error,
        }
    }

    pub fn set_mode(&self, mode: OfficeIntegrationMode) -> Result<OfficePlatformStatus, String> {
        apply_mode_selection(mode)?;
        write_mode_registry(mode)?;
        write_mode(&self.paths, mode)?;
        *self
            .mode
            .lock()
            .map_err(|_| "Windows Office mode lock is poisoned".to_string())? = mode;
        Ok(self.status())
    }
}

pub fn write_shared_configuration(
    executable: &Path,
    app_data_root: &Path,
    paths: &OfficePaths,
    certificate_thumbprint: &str,
    companion_port: u16,
    protocol_version: u32,
) -> Result<(), String> {
    registry_set_string(
        OFFICE_MODE_KEY,
        "ExecutablePath",
        &executable.to_string_lossy(),
    )?;
    registry_set_string(
        OFFICE_MODE_KEY,
        "AppDataRoot",
        &app_data_root.to_string_lossy(),
    )?;
    registry_set_string(
        OFFICE_MODE_KEY,
        "CertificatePath",
        &paths.certificate.to_string_lossy(),
    )?;
    registry_set_string(
        OFFICE_MODE_KEY,
        "CertificateThumbprint",
        certificate_thumbprint,
    )?;
    registry_set_dword(OFFICE_MODE_KEY, "CompanionPort", u32::from(companion_port))?;
    registry_set_dword(OFFICE_MODE_KEY, "ProtocolVersion", protocol_version)
}

/// The port the companion listens on in this run, for the add-ins and the MCP launcher
/// (CompanionPort stays the standard port, which install.json also names), and no
/// start error.
pub fn publish_companion_port(port: u16) -> Result<(), String> {
    registry_set_dword(OFFICE_MODE_KEY, COMPANION_ACTIVE_PORT_VALUE, u32::from(port))?;
    registry_set_string(OFFICE_MODE_KEY, COMPANION_START_ERROR_VALUE, "")
}

/// Why the companion does not listen although VisualTeX runs, for the add-ins' message.
pub fn publish_companion_start_error(error: &str) -> Result<(), String> {
    registry_set_string(
        OFFICE_MODE_KEY,
        COMPANION_START_ERROR_VALUE,
        &registry_text(error),
    )
}

/// One line of bounded length (a registry value shown in a message box).
fn registry_text(text: &str) -> String {
    text.split_whitespace()
        .collect::<Vec<_>>()
        .join(" ")
        .chars()
        .take(600)
        .collect()
}

pub(crate) fn set_app_editor_language(language: &str) -> Result<(), String> {
    let normalized = match language.trim().to_ascii_lowercase().as_str() {
        "cn" => "cn",
        "en" => "en",
        _ => return Err(format!("Unsupported VisualTeX language: {language}")),
    };
    registry_set_string(OFFICE_MODE_KEY, APP_LANGUAGE_VALUE, normalized)
}

pub(crate) fn set_word_formula_shortcuts(
    inline_shortcut: Option<&str>,
    inline_format: &str,
    display_shortcut: Option<&str>,
    display_format: &str,
) -> Result<(), String> {
    set_document_formula_shortcuts("Word", "Word", inline_shortcut, inline_format, display_shortcut, display_format)
}

/// WPS Writer's own formula shortcuts (the add-in in wps.exe reads WpsWriter* values).
pub(crate) fn set_wps_writer_formula_shortcuts(
    inline_shortcut: Option<&str>,
    inline_format: &str,
    display_shortcut: Option<&str>,
    display_format: &str,
) -> Result<(), String> {
    set_document_formula_shortcuts("WpsWriter", "WPS Writer", inline_shortcut, inline_format, display_shortcut, display_format)
}

/// `{prefix}InlineFormulaShortcut`/`Format` and `{prefix}DisplayFormulaShortcut`/`Format`.
fn set_document_formula_shortcuts(
    prefix: &str,
    host: &str,
    inline_shortcut: Option<&str>,
    inline_format: &str,
    display_shortcut: Option<&str>,
    display_format: &str,
) -> Result<(), String> {
    let inline_shortcut = normalize_office_formula_shortcut(inline_shortcut)?;
    let display_shortcut = normalize_office_formula_shortcut(display_shortcut)?;
    if !inline_shortcut.is_empty() && inline_shortcut == display_shortcut {
        return Err(format!("The inline and display {host} formula shortcuts must be different"));
    }
    let inline_format = normalize_office_formula_format(inline_format)?;
    let display_format = normalize_office_formula_format(display_format)?;
    registry_set_string(OFFICE_MODE_KEY, &format!("{prefix}InlineFormulaShortcut"), &inline_shortcut)?;
    registry_set_string(OFFICE_MODE_KEY, &format!("{prefix}InlineFormulaFormat"), inline_format)?;
    registry_set_string(OFFICE_MODE_KEY, &format!("{prefix}DisplayFormulaShortcut"), &display_shortcut)?;
    registry_set_string(OFFICE_MODE_KEY, &format!("{prefix}DisplayFormulaFormat"), display_format)
}

pub(crate) fn set_powerpoint_formula_shortcuts(
    svg_shortcut: Option<&str>,
    ole_shortcut: Option<&str>,
    inline_omml_shortcut: Option<&str>,
    display_omml_shortcut: Option<&str>,
) -> Result<(), String> {
    set_slide_formula_shortcuts("PowerPoint", "PowerPoint", [svg_shortcut, ole_shortcut, inline_omml_shortcut, display_omml_shortcut])
}

/// WPS Presentation's own formula shortcuts (the add-in in wpp.exe reads WpsPresentation* values).
pub(crate) fn set_wps_presentation_formula_shortcuts(
    svg_shortcut: Option<&str>,
    ole_shortcut: Option<&str>,
    inline_omml_shortcut: Option<&str>,
    display_omml_shortcut: Option<&str>,
) -> Result<(), String> {
    set_slide_formula_shortcuts("WpsPresentation", "WPS Presentation", [svg_shortcut, ole_shortcut, inline_omml_shortcut, display_omml_shortcut])
}

/// `{prefix}SvgFormulaShortcut`, `{prefix}OleFormulaShortcut`, `{prefix}InlineOmmlFormulaShortcut`
/// and `{prefix}DisplayOmmlFormulaShortcut`.
fn set_slide_formula_shortcuts(prefix: &str, host: &str, shortcuts: [Option<&str>; 4]) -> Result<(), String> {
    let shortcuts = [
        normalize_office_formula_shortcut(shortcuts[0])?,
        normalize_office_formula_shortcut(shortcuts[1])?,
        normalize_office_formula_shortcut(shortcuts[2])?,
        normalize_office_formula_shortcut(shortcuts[3])?,
    ];
    for left in 0..shortcuts.len() {
        if shortcuts[left].is_empty() {
            continue;
        }
        for right in (left + 1)..shortcuts.len() {
            if shortcuts[left] == shortcuts[right] {
                return Err(format!("{host} formula actions must use different shortcuts"));
            }
        }
    }
    for (name, value) in ["Svg", "Ole", "InlineOmml", "DisplayOmml"].iter().zip(shortcuts.iter()) {
        registry_set_string(OFFICE_MODE_KEY, &format!("{prefix}{name}FormulaShortcut"), value)?;
    }
    Ok(())
}

fn normalize_office_formula_format(value: &str) -> Result<&'static str, String> {
    match value.trim().to_ascii_lowercase().as_str() {
        "ole" => Ok("ole"),
        "omml" => Ok("omml"),
        _ => Err(format!("Unsupported Office formula format: {value}")),
    }
}

fn normalize_office_formula_shortcut(value: Option<&str>) -> Result<String, String> {
    let Some(value) = value.map(str::trim).filter(|value| !value.is_empty()) else {
        return Ok(String::new());
    };
    let parts = value.split('+').collect::<Vec<_>>();
    let Some(key) = parts.last() else {
        return Err("Office formula shortcut is empty".to_string());
    };
    let mut ctrl = false;
    let mut alt = false;
    let mut shift = false;
    for modifier in &parts[..parts.len().saturating_sub(1)] {
        match modifier.trim().to_ascii_lowercase().as_str() {
            "ctrl" if !ctrl => ctrl = true,
            "alt" if !alt => alt = true,
            "shift" if !shift => shift = true,
            _ => return Err(format!("Unsupported Office formula shortcut: {value}")),
        }
    }
    if !ctrl && !alt {
        return Err("Office formula shortcuts must include Ctrl or Alt".to_string());
    }
    let key = key.trim().to_ascii_uppercase();
    let valid_key = (key.len() == 1
        && key
            .chars()
            .all(|character| character.is_ascii_uppercase() || character.is_ascii_digit()))
        || key
            .strip_prefix('F')
            .and_then(|number| number.parse::<u8>().ok())
            .is_some_and(|number| (1..=24).contains(&number));
    if !valid_key {
        return Err(format!("Unsupported Office formula shortcut key: {key}"));
    }
    let normalized = [
        ctrl.then_some("Ctrl"),
        alt.then_some("Alt"),
        shift.then_some("Shift"),
        Some(key.as_str()),
    ]
    .into_iter()
    .flatten()
    .collect::<Vec<_>>()
    .join("+");
    if normalized == "Ctrl+Alt+O" {
        return Err("Ctrl+Alt+O is reserved for VisualTeX Quick OCR".to_string());
    }
    Ok(normalized)
}

pub fn word_formula_shortcut_conflicts() -> String {
    registry_string_value(OFFICE_MODE_KEY, WORD_FORMULA_SHORTCUT_CONFLICTS_VALUE).unwrap_or_default()
}

/// Whether the add-ins run in WPS Office (the installer's components page writes it; the
/// add-ins read it when a WPS window opens).
pub fn set_wps_host_enabled(enabled: bool) -> Result<(), String> {
    registry_set_dword(OFFICE_MODE_KEY, "Wps", u32::from(enabled))
}

/// The hosts the add-ins are installed for, as the installer recorded them: (Microsoft Office, WPS Office).
pub(crate) fn office_hosts_chosen() -> (bool, bool) {
    (
        !registry_dword_equals(OFFICE_MODE_KEY, "MicrosoftOffice", 0),
        !registry_dword_equals(OFFICE_MODE_KEY, "Wps", 0),
    )
}

/// The Office preferences an uninstall kept (office\office-preferences.json in the settings folder, which
/// remove_visualtex_leftovers.ps1 writes before it deletes the registry key): language, shortcuts, formula
/// formats, the Office and WPS switches. Values the registry does not have are put back; values it has
/// (the installer's or the user's since) stay.
pub fn restore_kept_office_preferences(settings_root: &Path) {
    let Ok(text) = fs::read_to_string(settings_root.join("office").join("office-preferences.json")) else {
        return;
    };
    let Ok(serde_json::Value::Object(values)) =
        serde_json::from_str::<serde_json::Value>(text.trim_start_matches('\u{feff}'))
    else {
        return;
    };
    for (name, value) in values {
        let preference = name.ends_with("Shortcut")
            || name.ends_with("Format")
            || matches!(name.as_str(), "Language" | "MicrosoftOffice" | "Wps");
        if !preference || registry_value_exists(OFFICE_MODE_KEY, &name) {
            continue;
        }
        let _ = match value {
            serde_json::Value::String(text) => registry_set_string(OFFICE_MODE_KEY, &name, &text),
            serde_json::Value::Number(number) => match number.as_u64().and_then(|n| u32::try_from(n).ok()) {
                Some(dword) => registry_set_dword(OFFICE_MODE_KEY, &name, dword),
                None => Ok(()),
            },
            _ => Ok(()),
        };
    }
}

pub fn background_start_enabled() -> bool {
    registry_value_exists(WINDOWS_RUN_KEY, WINDOWS_RUN_VALUE)
}

pub fn set_background_start_enabled(enabled: bool) -> Result<(), String> {
    if !enabled {
        return registry_delete_value(WINDOWS_RUN_KEY, WINDOWS_RUN_VALUE);
    }
    let executable = std::env::current_exe()
        .map_err(|error| format!("Unable to resolve the VisualTeX executable: {error}"))?;
    let executable = executable
        .to_str()
        .ok_or_else(|| "The VisualTeX executable path is not valid UTF-8".to_string())?;
    if executable.contains('"') {
        return Err("The VisualTeX executable path contains an unsupported quote".to_string());
    }
    registry_set_string(
        WINDOWS_RUN_KEY,
        WINDOWS_RUN_VALUE,
        &format!("\"{executable}\" --office-background"),
    )
}

fn mode_path(paths: &OfficePaths) -> PathBuf {
    paths.root.join("windows-office-mode.json")
}

fn read_mode(paths: &OfficePaths) -> Option<OfficeIntegrationMode> {
    let bytes = fs::read(mode_path(paths)).ok()?;
    serde_json::from_slice::<OfficeIntegrationMode>(&bytes).ok()
}

fn write_mode(paths: &OfficePaths, mode: OfficeIntegrationMode) -> Result<(), String> {
    fs::create_dir_all(&paths.root)
        .map_err(|error| format!("Unable to create Office settings directory: {error}"))?;
    let bytes = serde_json::to_vec_pretty(&mode)
        .map_err(|error| format!("Unable to serialize Office integration mode: {error}"))?;
    fs::write(mode_path(paths), bytes)
        .map_err(|error| format!("Unable to save Office integration mode: {error}"))
}

fn resolve_office_registry_view() -> RegistryView {
    let configured = match registry_string_value(OFFICE_MODE_KEY, "OfficePlatform")
        .as_deref()
        .map(str::trim)
    {
        Some("x86") => Some(RegistryView::Registry32),
        Some("x64") => Some(RegistryView::Registry64),
        _ => None,
    };

    if configured.is_some_and(office_registration_exists_in_view) {
        return configured.unwrap_or(RegistryView::Native);
    }
    if office_registration_exists_in_view(RegistryView::Registry64) {
        return RegistryView::Registry64;
    }
    if office_registration_exists_in_view(RegistryView::Registry32) {
        return RegistryView::Registry32;
    }
    configured.unwrap_or(RegistryView::Native)
}

fn office_registration_exists_in_view(view: RegistryView) -> bool {
    registry_key_exists_in_view(WORD_VSTO_KEY, view)
        || registry_key_exists_in_view(POWERPOINT_VSTO_KEY, view)
        || registry_key_exists_in_view(OLE_LOCAL_SERVER_KEY, view)
}

fn apply_mode_selection(mode: OfficeIntegrationMode) -> Result<(), String> {
    let office_registry_view = resolve_office_registry_view();
    let vsto_installed = registry_key_exists_in_view(WORD_VSTO_KEY, office_registry_view)
        && registry_key_exists_in_view(POWERPOINT_VSTO_KEY, office_registry_view);

    match mode {
        OfficeIntegrationMode::Vsto => {
            if !vsto_installed {
                return Err(
                    "Cannot enable native Office mode until both Word and PowerPoint add-ins are installed"
                        .to_string(),
                );
            }
            set_vsto_load_behavior(true, office_registry_view)?;
        }
        OfficeIntegrationMode::Auto => {
            if vsto_installed {
                set_vsto_load_behavior(true, office_registry_view)?;
            }
        }
    }
    Ok(())
}

fn set_vsto_load_behavior(enabled: bool, view: RegistryView) -> Result<(), String> {
    let value = if enabled { 3 } else { 0 };
    for key in [WORD_VSTO_KEY, POWERPOINT_VSTO_KEY] {
        if registry_key_exists_in_view(key, view)
            && !registry_dword_equals_in_view(key, "LoadBehavior", value, view)
        {
            registry_set_dword_in_view(key, "LoadBehavior", value, view)?;
        }
    }
    Ok(())
}

fn addin_registry_complete(
    addin_key: &str,
    clsid_key: &str,
    expected_class: &str,
    view: RegistryView,
) -> bool {
    registry_string_value_in_view(addin_key, "FriendlyName", view)
        .is_some_and(|value| !value.trim().is_empty())
        && registry_string_value_in_view(addin_key, "Description", view)
            .is_some_and(|value| !value.trim().is_empty())
        && (registry_string_value_in_view(addin_key, "Manifest", view).is_some()
            || registry_string_value_in_view(addin_key, "CodeBase", view).is_some())
        && registry_default_string_value_in_view(clsid_key, view)
            .is_some_and(|value| value.eq_ignore_ascii_case("mscoree.dll"))
        && registry_string_value_in_view(clsid_key, "Class", view)
            .is_some_and(|value| value == expected_class)
        && registry_string_value_in_view(clsid_key, "Assembly", view).is_some()
        && registry_string_value_in_view(clsid_key, "RuntimeVersion", view).is_some()
        && registry_string_value_in_view(clsid_key, "CodeBase", view).is_some()
}

fn registered_addin_file_exists(addin_key: &str, view: RegistryView) -> bool {
    let value = registry_string_value_in_view(addin_key, "Manifest", view)
        .or_else(|| registry_string_value_in_view(addin_key, "CodeBase", view));
    let Some(value) = value else {
        return false;
    };
    let normalized = value
        .trim()
        .trim_end_matches("|vstolocal")
        .trim_end_matches('|');
    let path = normalized
        .strip_prefix("file:///")
        .or_else(|| normalized.strip_prefix("file://"))
        .unwrap_or(normalized)
        .replace('/', "\\")
        .replace("%20", " ");
    PathBuf::from(path).is_file()
}

fn native_ole_local_server_healthy(view: RegistryView) -> bool {
    let executable = registry_string_value_in_view(
        OLE_LOCAL_SERVER_KEY,
        "ServerExecutable",
        view,
    )
    .or_else(|| registry_default_string_value_in_view(OLE_LOCAL_SERVER_KEY, view));
    let Some(executable) = executable else {
        return false;
    };
    let executable = executable.trim().trim_matches('"');
    !executable.is_empty() && PathBuf::from(executable).is_file()
}

pub(crate) fn word_numbering_user_preferences() -> (bool, String) {
    let numbered = registry_dword_equals(
        WORD_USER_PREFERENCES_KEY,
        WORD_DEFAULT_NUMBERED_VALUE,
        1,
    );
    let format = registry_string_value(
        WORD_USER_PREFERENCES_KEY,
        WORD_DEFAULT_NUMBER_FORMAT_VALUE,
    )
    .map(|value| normalize_word_number_format(&value))
    .unwrap_or_else(|| "continuous".to_string());
    (numbered, format)
}

pub(crate) fn set_word_numbering_user_preferences(
    numbered: bool,
    format: &str,
) -> Result<(), String> {
    registry_set_dword(
        WORD_USER_PREFERENCES_KEY,
        WORD_DEFAULT_NUMBERED_VALUE,
        u32::from(numbered),
    )?;
    registry_set_string(
        WORD_USER_PREFERENCES_KEY,
        WORD_DEFAULT_NUMBER_FORMAT_VALUE,
        &normalize_word_number_format(format),
    )
}

/// A preset id, or custom:<format> as the Word add-in writes it (the add-in
/// checks the format itself and numbers continuously when it cannot use it).
fn normalize_word_number_format(value: &str) -> String {
    let value = value.trim();
    match value {
        "heading1-dot" | "heading1-dash" | "heading2-dot" | "heading2-dash" => value.to_string(),
        _ if value.len() > "custom:".len()
            && value.starts_with("custom:")
            && value.chars().count() <= "custom:".len() + 255
            && !value.chars().any(char::is_control) =>
        {
            value.to_string()
        }
        _ => "continuous".to_string(),
    }
}

fn write_mode_registry(mode: OfficeIntegrationMode) -> Result<(), String> {
    let value = match mode {
        OfficeIntegrationMode::Auto => "auto",
        OfficeIntegrationMode::Vsto => "vsto",
    };
    registry_set_string(OFFICE_MODE_KEY, "Mode", value)
}

fn registry_set_string(key: &str, name: &str, value: &str) -> Result<(), String> {
    registry_add_in_view(key, name, "REG_SZ", value, RegistryView::Native)
}

fn registry_set_dword(key: &str, name: &str, value: u32) -> Result<(), String> {
    registry_set_dword_in_view(key, name, value, RegistryView::Native)
}

fn registry_set_dword_in_view(
    key: &str,
    name: &str,
    value: u32,
    view: RegistryView,
) -> Result<(), String> {
    registry_add_in_view(key, name, "REG_DWORD", &value.to_string(), view)
}

fn registry_delete_value(key: &str, name: &str) -> Result<(), String> {
    if !registry_value_exists(key, name) {
        return Ok(());
    }
    let output = hidden_command("reg.exe")
        .args(["delete", key, "/v", name, "/f"])
        .output()
        .map_err(|error| format!("Unable to update Windows startup state: {error}"))?;
    if output.status.success() {
        Ok(())
    } else {
        Err(format!(
            "Unable to update Windows startup state: {}",
            String::from_utf8_lossy(&output.stderr).trim()
        ))
    }
}

fn registry_add_in_view(
    key: &str,
    name: &str,
    value_type: &str,
    value: &str,
    view: RegistryView,
) -> Result<(), String> {
    let mut command = hidden_command("reg.exe");
    command.args(["add", key, "/v", name, "/t", value_type, "/d", value, "/f"]);
    append_registry_view_flag(&mut command, view);
    let output = command
        .output()
        .map_err(|error| format!("Unable to update Windows Office registry state: {error}"))?;
    if output.status.success() {
        Ok(())
    } else {
        Err(format!(
            "Unable to update Windows Office registry state: {}",
            String::from_utf8_lossy(&output.stderr).trim()
        ))
    }
}

fn append_registry_view_flag(command: &mut Command, view: RegistryView) {
    if let Some(flag) = view.reg_flag() {
        command.arg(flag);
    }
}

fn windows_certificate_trusted(paths: &OfficePaths) -> bool {
    if !paths.certificate.is_file() {
        return false;
    }
    let Some(thumbprint) = registry_string_value(OFFICE_MODE_KEY, "CertificateThumbprint") else {
        return false;
    };
    let normalized_thumbprint = thumbprint.replace(' ', "").to_ascii_uppercase();
    if normalized_thumbprint.is_empty()
        || !normalized_thumbprint
            .chars()
            .all(|character| character.is_ascii_hexdigit())
    {
        return false;
    }
    let certificate_key = format!(
        r"HKCU\Software\Microsoft\SystemCertificates\Root\Certificates\{}",
        normalized_thumbprint
    );
    registry_key_exists_in_view(&certificate_key, RegistryView::Native)
}

fn registry_default_string_value_in_view(key: &str, view: RegistryView) -> Option<String> {
    registry_string_value_in_view(key, "", view)
}

fn registry_string_value(key: &str, value: &str) -> Option<String> {
    registry_string_value_in_view(key, value, RegistryView::Native)
}

// Read through the registry API: a reg.exe process per value took about 25 ms, and the
// status reads some 30 values.
fn registry_string_value_in_view(
    key: &str,
    value: &str,
    view: RegistryView,
) -> Option<String> {
    let (root, sub_key) = registry_root(key)?;
    registry_string(root, sub_key, value, view.api_flag())
        .map(|text| text.trim().to_string())
        .filter(|text| !text.is_empty())
}

fn registry_root(key: &str) -> Option<(HKEY, &str)> {
    let (root, sub_key) = key.split_once('\\')?;
    match root {
        "HKLM" => Some((HKEY_LOCAL_MACHINE, sub_key)),
        "HKCU" => Some((HKEY_CURRENT_USER, sub_key)),
        _ => None,
    }
}

fn registry_key_exists_in_view(key: &str, view: RegistryView) -> bool {
    let Some((root, sub_key)) = registry_root(key) else {
        return false;
    };
    let mut handle = HKEY::default();
    let opened = unsafe {
        RegOpenKeyExW(root, &HSTRING::from(sub_key), None, KEY_READ | view.access_flag(), &mut handle)
    };
    if opened.is_err() {
        return false;
    }
    unsafe {
        let _ = RegCloseKey(handle);
    }
    true
}

fn registry_value_exists(key: &str, value: &str) -> bool {
    registry_root(key).is_some_and(|(root, sub_key)| {
        wps_status::registry_value_exists(root, sub_key, value, RegistryView::Native.api_flag())
    })
}

fn registry_dword_equals(key: &str, value: &str, expected: u32) -> bool {
    registry_dword_equals_in_view(key, value, expected, RegistryView::Native)
}

/// A DWORD, or its number written as text.
fn registry_dword_equals_in_view(
    key: &str,
    value: &str,
    expected: u32,
    view: RegistryView,
) -> bool {
    let Some((root, sub_key)) = registry_root(key) else {
        return false;
    };
    registry_dword(root, sub_key, value, view.api_flag())
        .or_else(|| registry_string_value_in_view(key, value, view)?.parse().ok())
        == Some(expected)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn registry_text_is_one_bounded_line() {
        assert_eq!(
            registry_text("cannot listen:\r\n  port 43127 is in use\n"),
            "cannot listen: port 43127 is in use",
        );
        assert_eq!(registry_text(&"x".repeat(2000)).chars().count(), 600);
        assert_eq!(registry_text(""), "");
    }

    #[test]
    fn registry_reads_what_was_written() {
        const KEY: &str = r"HKCU\Software\VisualTeX\RegistryReadTest";
        registry_set_string(KEY, "Text", "公式 编辑器").unwrap();
        registry_set_dword(KEY, "Number", 3).unwrap();
        registry_set_string(KEY, "NumberText", "3").unwrap();
        registry_set_string(KEY, "Empty", "").unwrap();

        assert_eq!(registry_string_value(KEY, "Text").as_deref(), Some("公式 编辑器"));
        assert_eq!(registry_string_value(KEY, "Empty"), None);
        assert_eq!(registry_string_value(KEY, "Missing"), None);
        assert_eq!(registry_default_string_value_in_view(KEY, RegistryView::Native), None);
        assert!(registry_dword_equals(KEY, "Number", 3));
        assert!(registry_dword_equals(KEY, "NumberText", 3));
        assert!(!registry_dword_equals(KEY, "Number", 1));
        assert!(!registry_dword_equals(KEY, "Missing", 0));
        assert!(registry_value_exists(KEY, "Empty"));
        assert!(!registry_value_exists(KEY, "Missing"));
        assert!(registry_key_exists_in_view(KEY, RegistryView::Native));

        let deleted = hidden_command("reg.exe").args(["delete", KEY, "/f"]).output().unwrap();
        assert!(deleted.status.success());
        assert!(!registry_key_exists_in_view(KEY, RegistryView::Native));
    }
}

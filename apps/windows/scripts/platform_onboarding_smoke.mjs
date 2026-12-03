import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import {
  VISUALTEX_QQ_GROUP_NUMBER,
  VISUALTEX_QQ_GROUP_QR_DATA_URL,
} from "../../shared/visualtex-app/src/assets/visualtexQqGroup.ts";

assert.equal(VISUALTEX_QQ_GROUP_NUMBER, "1045801770");
assert(VISUALTEX_QQ_GROUP_QR_DATA_URL.startsWith("data:image/png;base64,"));
assert(Buffer.from(VISUALTEX_QQ_GROUP_QR_DATA_URL.split(",")[1], "base64").length > 10_000);

const appSource = await readFile("../shared/visualtex-app/src/App.tsx", "utf8");
const updateDialogSource = await readFile("../shared/visualtex-app/src/components/UpdateDialog.tsx", "utf8");
const stylesSource = await readFile("../shared/visualtex-app/src/styles/app.css", "utf8");
const windowsSettingsSource = await readFile("src/components/WindowsOfficeIntegrationSettings.tsx", "utf8");
const mainSource = await readFile("src-tauri/src/main.rs", "utf8");
const lifecycleSource = await readFile("src-tauri/src/office/lifecycle.rs", "utf8");
const windowsBackendSource = await readFile("src-tauri/src/office/windows_backend.rs", "utf8");
const hooksSource = await readFile("src-tauri/windows/hooks.nsh", "utf8");
const installOleSource = await readFile("scripts/install_windows_ole.ps1", "utf8");
const installVstoSource = await readFile("scripts/install_windows_vsto.ps1", "utf8");
const runtimeTestSource = await readFile("scripts/test_windows_office_runtime.ps1", "utf8");
const uninstallVstoSource = await readFile("scripts/uninstall_windows_vsto.ps1", "utf8");
const removeCertificateSource = await readFile("scripts/remove_windows_office_certificate.ps1", "utf8");
const windowsBundleSource = await readFile("src-tauri/tauri.windows.conf.json", "utf8");
const certificateSource = await readFile("scripts/ensure_windows_office_certificate.ps1", "utf8");

assert(updateDialogSource.includes("update-community-card"));
assert(updateDialogSource.includes("VISUALTEX_QQ_GROUP_QR_DATA_URL"));
assert(updateDialogSource.includes("VISUALTEX_QQ_GROUP_NUMBER"));
assert(updateDialogSource.includes("docs/images/wechat-pay.jpg"));
assert(updateDialogSource.includes("docs/images/alipay.jpg"));
assert(updateDialogSource.includes("打赏完全自愿，不影响任何功能"));
assert(updateDialogSource.includes('className="update-community-qr-row"'));
assert(stylesSource.includes(".update-community-qr-row img"));
assert(stylesSource.includes("grid-template-columns: repeat(3, minmax(0, 1fr))"));
assert(!appSource.includes('from "./components/OnboardingTour"'));
assert(!appSource.includes("<OnboardingTour"));
assert(!appSource.includes("新手教程"));
assert(!appSource.includes("Quick tour"));
assert(windowsSettingsSource.includes('"set_office_background_start"'));
assert(mainSource.includes('#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]'));
assert(lifecycleSource.includes("pub fn set_office_background_start"));
assert(lifecycleSource.includes("set_background_start_enabled(enabled)"));
assert(lifecycleSource.includes("powershell_compatible_path"));
assert(lifecycleSource.includes("hidden_windows_command"));
assert(lifecycleSource.includes("CREATE_NO_WINDOW"));
assert(lifecycleSource.includes('run_windows_script(&app, "install_windows_vsto.ps1", &arguments)'));
assert(lifecycleSource.includes("OfficeIntegrationMode::Vsto"));
assert(lifecycleSource.includes('run_windows_script(&app, "test_windows_office_runtime.ps1", &arguments)'));
assert(!lifecycleSource.includes("OfficeIntegrationMode::Ole"));
assert(!windowsBundleSource.includes('"../scripts/install_windows_ole.ps1"'));
assert(!windowsBundleSource.includes('"../scripts/uninstall_windows_ole.ps1"'));
assert(!windowsBundleSource.includes('"../office/windows/ole/manifests/"'));
assert(windowsBundleSource.includes('"../scripts/test_windows_office_runtime.ps1"'));
assert(installVstoSource.includes("Assert-NoOfficeProcesses"));
assert(installVstoSource.includes("MSIRESTARTMANAGERCONTROL=Disable"));
// the add-ins are .NET COM add-ins: Office loads them without Microsoft's VSTO Runtime, which is not shipped
assert(!installVstoSource.includes("Assert-VstoRuntimeInstalled"));
assert(!windowsBundleSource.includes("vstor_redist"));
assert(installVstoSource.includes("Assert-NetFramework472Installed"));
assert(installVstoSource.includes("$minimumRelease = 461808"));
assert(installVstoSource.includes("Resolve-MachineOfficeInstallRoot"));
assert(installVstoSource.includes("ProgramW6432"));
assert(installVstoSource.includes("Resolve-PowerShellExecutable"));
assert(installVstoSource.includes("ArchitectureRelaunched"));
assert(installVstoSource.includes("Remove-LegacyPerUserOfficeRegistration"));
assert(installVstoSource.includes("Assert-ManagedComActivation"));
assert(installVstoSource.includes("Stop-VisualTeXProcessesForRepair"));
assert(installVstoSource.includes('$startInfo.Verb = "runas"'));
// a declined administrator prompt, and every failure, reach the caller as one "REASON: " line
assert(installVstoSource.includes("Test-ElevationDeclined"));
assert(installVstoSource.includes('Write-Output ("REASON: " + $reason)'));
// neither Microsoft Office nor WPS Office: exit 5 before any administrator prompt
assert(installVstoSource.includes("[switch]$DetectOnly"));
assert(/Stop-WithReason "Neither Microsoft Office nor WPS Office[^"]*" 5/.test(installVstoSource));
// a cleaner that deleted Windows Installer's copy of an add-in package must not block its removal
assert(installVstoSource.includes("Restore-CachedOfficePackage"));
// WPS's own lists of add-ins it stopped loading (by ProgID or CLSID) are cleared by an installation or Repair
assert(installVstoSource.includes("Remove-VisualTeXWpsLoadRecords"));
assert(uninstallVstoSource.includes("Restore-CachedOfficePackage"));
assert(uninstallVstoSource.includes('$startInfo.Verb = "runas"'));
assert(uninstallVstoSource.includes("[string]$ReasonPath"));
assert(windowsBundleSource.includes('"../scripts/windows_office_diagnosis.ps1"'));
assert(installVstoSource.includes("Static files and registry installation verified successfully"));
assert(installVstoSource.includes("Static Office integration installed and verified"));
assert(installVstoSource.includes("deferred to the non-elevated installer stage"));
assert(!installVstoSource.includes("& $runtimeScript"));
assert(!installVstoSource.includes("chain-verified"));
assert(runtimeTestSource.includes("Get-ComAddInItem"));
assert(runtimeTestSource.includes("Resolve-OfficeExecutablePath"));
assert(runtimeTestSource.includes("Resolve-PowerShellExecutable"));
assert(runtimeTestSource.includes("ArchitectureRelaunched"));
assert(runtimeTestSource.includes("ProgramW6432"));
assert(runtimeTestSource.includes("GetActiveObject"));
assert(runtimeTestSource.includes("Start-CompanionAsInteractiveUser"));
assert(runtimeTestSource.includes("must run in the interactive user's non-elevated session"));
assert(!runtimeTestSource.includes("Shell.Application"));
assert(runtimeTestSource.includes('startupMode = "desktop-executable-rot"'));
assert(runtimeTestSource.includes("RuntimeVerificationPending"));
assert(runtimeTestSource.includes("desktop application did not enumerate"));
assert(runtimeTestSource.includes("Get-ManagedComRegistrationState"));
assert(runtimeTestSource.includes("Native Office integration installed and verified successfully"));
assert(windowsBackendSource.includes("hidden_command"));
assert(windowsBackendSource.includes("CREATE_NO_WINDOW"));
assert(windowsBackendSource.includes('HKLM\\Software\\Microsoft\\Office\\Word\\Addins\\VisualTeX.WordVsto'));
assert(windowsBackendSource.includes('HKLM\\Software\\Microsoft\\Office\\PowerPoint\\Addins\\VisualTeX.PowerPointVsto'));
assert(windowsBackendSource.includes('HKLM\\Software\\Classes\\CLSID'));
assert(windowsBackendSource.includes('Some("/reg:32")'));
assert(windowsBackendSource.includes('Some("/reg:64")'));
assert(windowsBackendSource.includes("resolve_office_registry_view"));
assert(!windowsBackendSource.includes('HKCU\\Software\\Microsoft\\Office\\Word\\Addins\\VisualTeX.WordVsto'));
assert(!windowsBackendSource.includes('HKCU\\Software\\Classes\\CLSID'));
assert(!windowsBackendSource.includes("OLE_CATALOG_KEY"));
assert(!windowsBackendSource.includes("register_ole_catalog"));
assert(hooksSource.includes("${NSD_Check} $VisualTeXMsOfficeCheckbox"));
assert(hooksSource.includes("VisualTeXRepairMainUninstallRegistration"));
assert(hooksSource.includes('$INSTDIR == "$PROFILE\\AppData\\VisualTeX"'));
assert(hooksSource.includes("vsto-uninstall-bootstrap"));
// a failed Office removal never keeps VisualTeX installed: retry, ignore or abort with the cause; a newer
// installer running this uninstaller (VISUALTEX_REINSTALL) goes on without asking
const preUninstallHookSource = hooksSource.slice(
  hooksSource.indexOf("!macro NSIS_HOOK_PREUNINSTALL"),
  hooksSource.indexOf("!macro NSIS_HOOK_POSTUNINSTALL"),
);
assert(preUninstallHookSource.includes("MB_ABORTRETRYIGNORE"));
assert(preUninstallHookSource.includes("ReadEnvStr $2 VISUALTEX_REINSTALL"));
assert(preUninstallHookSource.includes('-ReasonPath "$PLUGINSDIR\\visualtex-office-uninstall-reason.txt"'));
assert(hooksSource.includes("Call VisualTeXEnsureInstallFolderWritable"));
assert(hooksSource.includes("-DiagnosisMode InstallFolder"));
assert(hooksSource.includes("-DiagnosisMode PreviousUninstall"));
assert(hooksSource.includes('StrCmp $0 "5" visualtex_office_no_host'));
assert(hooksSource.includes("NSIS_HOOK_POSTUNINSTALL"));
assert(hooksSource.includes('DeleteRegKey HKCU "Software\\visualtex\\VisualTeX"'));
assert(hooksSource.includes('RMDir /r "$INSTDIR"'));
assert(hooksSource.includes("OfficeSessions user data"));
assert(hooksSource.includes("Remove only known legacy application payloads."));
assert(hooksSource.includes("ocr-storage.json included, itself at its first start"));
assert(!hooksSource.includes('RMDir /r "$APPDATA\\VisualTeX"'));
assert(!hooksSource.includes('Delete "$APPDATA\\VisualTeX\\ocr-storage.json"'));
const postUninstallHookSource = hooksSource.slice(hooksSource.indexOf("!macro NSIS_HOOK_POSTUNINSTALL"));
assert(postUninstallHookSource.includes("GetCurrentProcessId"));
assert(postUninstallHookSource.includes("Wait-Process -Id $0"));
assert(postUninstallHookSource.includes("Remove-Item -LiteralPath '$INSTDIR'"));
assert(!postUninstallHookSource.includes('RMDir /r "$APPDATA\\VisualTeX"'));
assert(uninstallVstoSource.includes("ArchitectureRelaunched"));
assert(uninstallVstoSource.includes("$process.WaitForExit()"));
assert(
  uninstallVstoSource.includes('"/L*v", (Quote-ProcessArgument $msiLog)'),
  "Office MSI uninstall log path must remain quoted for user profiles containing spaces",
);
assert(uninstallVstoSource.includes("vsto-uninstall-bootstrap-$stamp.log"));
assert(uninstallVstoSource.includes("remove_windows_office_certificate.ps1"));
assert(uninstallVstoSource.includes("Get-Process visualtex"));
assert(removeCertificateSource.includes("reg.exe"));
assert(removeCertificateSource.includes("SystemCertificates\\Root\\Certificates"));
assert(removeCertificateSource.includes("TimeoutSeconds"));
assert(!removeCertificateSource.includes("X509Store"));
assert(!removeCertificateSource.includes("certutil.exe"));
assert(!hooksSource.includes("-CompanionOnly"));
assert(hooksSource.includes("visualtex_office_static_installed"));
assert(hooksSource.includes("RuntimeVerificationPending"));
assert(hooksSource.includes("without leaving a resident VisualTeX process"));
assert(hooksSource.includes("Companion and Word/PowerPoint connection verification are deferred"));
assert(hooksSource.includes('StrCpy $VisualTeXOfficeChoice "native"'));
assert(hooksSource.includes('-VisualTeXPath "$INSTDIR\\${MAINBINARYNAME}.exe"'));
assert(!hooksSource.includes('-VisualTeXPath "$INSTDIR\\VisualTeX.exe"'));
assert(!hooksSource.includes('install_windows_ole.ps1'));
assert(installOleSource.includes("forwarding to the native Ribbon + OLE LocalServer installer"));
assert(certificateSource.includes("Add-CertificateToCurrentUserStore Root $certificate"));
assert(certificateSource.includes("StoreLocation]::CurrentUser"));
assert(!certificateSource.includes("certutil.exe"));
assert(certificateSource.includes('ArgumentList "--office-bootstrap"'));
assert(certificateSource.includes("WaitForExit(30000)"));
assert(!certificateSource.includes('ArgumentList "--office-background"'));
assert(certificateSource.includes('Split-Path -Parent $PSScriptRoot'));

console.log("Windows onboarding and Office integration controls passed.");

import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import { dirname, resolve } from "node:path";
import process from "node:process";
import {
  windowsPowerShellEnvironment,
  windowsPowerShellPath,
} from "./windows_powershell.mjs";

const require = createRequire(import.meta.url);

function run(command, args, env = process.env) {
  const isWindowsCmd =
    process.platform === "win32" && command.toLowerCase().endsWith(".cmd");
  const executable = isWindowsCmd ? (process.env.ComSpec ?? "cmd.exe") : command;
  const executableArgs = isWindowsCmd
    ? ["/d", "/s", "/c", command, ...args]
    : args;
  console.log(`\n> ${command} ${args.join(" ")}`);
  const result = spawnSync(executable, executableArgs, {
    stdio: "inherit",
    shell: false,
    env,
  });
  if (result.error) throw result.error;
  if (result.status !== 0) process.exit(result.status ?? 1);
}

function preparePatchedNsisTemplate({ targetRoot = null } = {}) {
  const nativePackage =
    process.arch === "arm64"
      ? "@tauri-apps/cli-win32-arm64-msvc"
      : "@tauri-apps/cli-win32-x64-msvc";
  const nativeCliPath = require.resolve(nativePackage);
  const binary = readFileSync(nativeCliPath);

  let template;
  for (const newline of ["\r\n", "\n"]) {
    const startMarker = Buffer.from(`Unicode true${newline}ManifestDPIAware true`);
    const endMarker = Buffer.from(
      `  !insertmacro SetLnkAppUserModelId "$DESKTOP\\\${PRODUCTNAME}.lnk"${newline}FunctionEnd${newline}`,
    );
    const start = binary.indexOf(startMarker);
    const endStart = start >= 0 ? binary.indexOf(endMarker, start) : -1;
    if (start >= 0 && endStart >= 0) {
      template = binary
        .subarray(start, endStart + endMarker.length)
        .toString("utf8")
        .replace(/\r\n/g, "\n");
      break;
    }
  }
  if (!template) {
    throw new Error(
      `Unable to extract the exact NSIS installer template from ${nativeCliPath}`,
    );
  }

  const functionStart = "Function PageReinstall\n";
  if (template.split(functionStart).length !== 2) {
    throw new Error("The Tauri NSIS PageReinstall function changed unexpectedly");
  }
  const acceptanceStart = [
    "Function PageReinstall",
    "  ; Installed-release acceptance uses a clean custom directory and must not",
    "  ; enter maintenance mode for another installed VisualTeX copy.",
    "  ${GetParameters} $R7",
    "  ClearErrors",
    '  ${GetOptions} $R7 "/VISUALTEXACCEPTANCE" $R8',
    "  ${IfNot} ${Errors}",
    "    Abort",
    "  ${EndIf}",
    "",
  ].join("\n");
  template = template.replace(functionStart, acceptanceStart);

  const oldSelection = [
    "    ; Check the first radio button if this the first time",
    "    ; we enter this page or if the second button wasn't",
    "    ; selected the last time we were on this page",
    "    ${If} $ReinstallPageCheck <> 2",
    "      SendMessage $R2 ${BM_SETCHECK} ${BST_CHECKED} 0",
    "    ${Else}",
    "      SendMessage $R3 ${BM_SETCHECK} ${BST_CHECKED} 0",
    "    ${EndIf}",
    "",
    "    ${NSD_SetFocus} $R2",
  ].join("\n");
  const newSelection = [
    '    ; Same-version maintenance defaults to the second option, "Uninstall',
    '    ; VisualTeX". Preserve an explicit user selection when navigating back.',
    "    ; Upgrade/downgrade pages keep Tauri's original first-option default.",
    "    ${If} $R0 = 0",
    "      ${If} $ReinstallPageCheck = 1",
    "        SendMessage $R2 ${BM_SETCHECK} ${BST_CHECKED} 0",
    "        ${NSD_SetFocus} $R2",
    "      ${Else}",
    "        SendMessage $R3 ${BM_SETCHECK} ${BST_CHECKED} 0",
    "        StrCpy $ReinstallPageCheck 2",
    "        ${NSD_SetFocus} $R3",
    "      ${EndIf}",
    "    ${Else}",
    "      ${If} $ReinstallPageCheck <> 2",
    "        SendMessage $R2 ${BM_SETCHECK} ${BST_CHECKED} 0",
    "        ${NSD_SetFocus} $R2",
    "      ${Else}",
    "        SendMessage $R3 ${BM_SETCHECK} ${BST_CHECKED} 0",
    "        ${NSD_SetFocus} $R3",
    "      ${EndIf}",
    "    ${EndIf}",
  ].join("\n");
  if (!template.includes(oldSelection)) {
    throw new Error(
      "The Tauri NSIS maintenance selection block changed unexpectedly; refusing an unverified installer build",
    );
  }
  template = template.replace(oldSelection, newSelection);

  const oldSameVersionLeave = [
    "  ${If} $R0 = 0 ; Same version, proceed",
    "    ${If} $R1 = 1              ; User chose to add/reinstall",
    "      Goto reinst_done",
    "    ${Else}                    ; User chose to uninstall",
    "      Goto reinst_uninstall",
    "    ${EndIf}",
  ].join("\n");
  const newSameVersionLeave = [
    "  ${If} $R0 = 0 ; Same version: always remove the installed payload before reinstalling.",
    "    ; Tauri's in-place same-version path can leave the previous EXE/resources",
    "    ; untouched while still running post-install hooks from the stale install.",
    "    ; Force a real uninstall so this installer writes its exact payload.",
    "    Goto reinst_uninstall",
  ].join("\n");
  if (!template.includes(oldSameVersionLeave)) {
    throw new Error(
      "The Tauri NSIS same-version PageLeaveReinstall block changed unexpectedly; refusing an installer that can retain stale payload files",
    );
  }
  template = template.replace(oldSameVersionLeave, newSameVersionLeave);

  const oldReinstallUninstallAnchor = [
    "  reinst_uninstall:",
    "    HideWindow",
    "    ClearErrors",
  ].join("\n");
  const newReinstallUninstallAnchor = [
    "  reinst_uninstall:",
    "    ; Stop only the owned VisualTeX native-render service before invoking",
    "    ; the previous uninstaller. Older uninstallers may still contain the",
    "    ; legacy MathType process-path guard; removing the service-owned Session 0",
    "    ; tree prevents that old guard from encountering inaccessible private PIDs.",
    "    Call VisualTeXEnsureNativeRendererStopped",
    "    ; The previous uninstaller inherits this: its input-method step leaves the",
    "    ; machine-wide input method and the user's keyboard for this installation,",
    "    ; instead of removing them (a UAC prompt) for the install step to add again.",
    "    System::Call 'kernel32::SetEnvironmentVariable(t \"VISUALTEX_REINSTALL\", t \"1\")'",
    "    HideWindow",
    "    ClearErrors",
  ].join("\n");
  if (!template.includes(oldReinstallUninstallAnchor)) {
    throw new Error(
      "The Tauri NSIS reinstall-uninstall anchor changed unexpectedly; refusing an update that cannot stop the owned native-render service before the previous uninstaller",
    );
  }
  template = template.replace(oldReinstallUninstallAnchor, newReinstallUninstallAnchor);

  // An earlier uninstaller that fails sent the user back to this page with no way forward (a same-version
  // reinstall always uninstalls first). Releases before 1.3.1 stop, and return 1 as a cancelled uninstall
  // does, whenever they cannot remove the Office integration - for example after a forced uninstall left
  // the renderer service behind. Say why, from that uninstaller's own log, and offer to install over it:
  // this installer replaces every file and installs the Office integration again.
  const oldPreviousUninstallFailure = [
    "      ; User cancelled NSIS uninstaller? return to select un/reinstall page",
    "      ${If} $0 = 1",
    "        Abort",
    "      ${EndIf}",
    "",
    "      ; Other erros? show generic error message and return to select un/reinstall page",
    '      MessageBox MB_ICONEXCLAMATION "$(unableToUninstall)"',
    "      Abort",
  ].join("\n");
  const newPreviousUninstallFailure = [
    "      ; VisualTeX: the earlier uninstaller failed or was cancelled. Name the cause it logged and",
    "      ; offer to install over it; No returns to this page.",
    "      Call VisualTeXExplainPreviousUninstall",
    "      Pop $1",
    '      MessageBox MB_ICONEXCLAMATION|MB_YESNO "$1" IDYES reinst_done',
    "      Abort",
  ].join("\n");
  if (!template.includes(oldPreviousUninstallFailure)) {
    throw new Error(
      "The Tauri NSIS previous-uninstaller failure block changed unexpectedly; refusing an installer that would leave users of a failing uninstaller without a way to install",
    );
  }
  template = template.replace(oldPreviousUninstallFailure, newPreviousUninstallFailure);

  const oldUninstallOrdering = [
    "Section Uninstall",
    "",
    "  !ifmacrodef NSIS_HOOK_PREUNINSTALL",
    "    !insertmacro NSIS_HOOK_PREUNINSTALL",
    "  !endif",
    "",
    '  !insertmacro CheckIfAppIsRunning "${MAINBINARYNAME}.exe" "${PRODUCTNAME}"',
  ].join("\n");
  const newUninstallOrdering = [
    "Section Uninstall",
    "",
    "  ; Refuse the uninstall before any destructive VisualTeX hook runs.",
    "  ; The Office-uninstall hook removes the machine-wide VSTO MSI, so running",
    "  ; it before CheckIfAppIsRunning can leave the desktop app installed but",
    "  ; its Word/PowerPoint integration removed when a same-version reinstall",
    "  ; meets a still-running VisualTeX process.",
    '  !insertmacro CheckIfAppIsRunning "${MAINBINARYNAME}.exe" "${PRODUCTNAME}"',
    "",
    "  !ifmacrodef NSIS_HOOK_PREUNINSTALL",
    "    !insertmacro NSIS_HOOK_PREUNINSTALL",
    "  !endif",
  ].join("\n");
  if (!template.includes(oldUninstallOrdering)) {
    throw new Error(
      "The Tauri NSIS uninstall ordering changed unexpectedly; refusing a build where Office integration could be removed before the running-app guard",
    );
  }
  template = template.replace(oldUninstallOrdering, newUninstallOrdering);

  const oldMaintenancePageAnchor = [
    "; 4. Custom page to ask user if he wants to reinstall/uninstall",
    ";    only if a previous installation was detected",
    "Var ReinstallPageCheck",
    "Page custom PageReinstall PageLeaveReinstall",
  ].join("\n");
  const newMaintenancePageAnchor = [
    "; 4. VisualTeX components (Office and WPS add-ins, input method) and the Office-process guard",
    ";    This must run before Tauri maintenance can uninstall an existing build.",
    "Page custom VisualTeXOfficePageCreate VisualTeXOfficePageLeave",
    "",
    "; 5. Custom page to ask user if he wants to reinstall/uninstall",
    ";    only if a previous installation was detected",
    "Var ReinstallPageCheck",
    "Page custom PageReinstall PageLeaveReinstall",
  ].join("\n");
  if (!template.includes(oldMaintenancePageAnchor)) {
    throw new Error(
      "The Tauri NSIS maintenance-page anchor changed unexpectedly; refusing a build where Office may be uninstalled before the running-Office guard",
    );
  }
  template = template.replace(oldMaintenancePageAnchor, newMaintenancePageAnchor);

  const oldInstallerPageSequence = [
    "; 5. Choose install directory page",
    "!define MUI_PAGE_CUSTOMFUNCTION_PRE SkipIfPassive",
    "!insertmacro MUI_PAGE_DIRECTORY",
    "",
    "; 6. Start menu shortcut page",
    "Var AppStartMenuFolder",
  ].join("\n");
  const newInstallerPageSequence = [
    "; 6. Choose install directory page",
    "!define MUI_PAGE_CUSTOMFUNCTION_PRE SkipIfPassive",
    "!insertmacro MUI_PAGE_DIRECTORY",
    "",
    "; 7. Start menu shortcut page",
    "Var AppStartMenuFolder",
  ].join("\n");
  if (!template.includes(oldInstallerPageSequence)) {
    throw new Error(
      "The Tauri NSIS installer page sequence changed unexpectedly; refusing a build where the VisualTeX components page might be hidden",
    );
  }
  template = template.replace(oldInstallerPageSequence, newInstallerPageSequence);

  const oldResourceCopy = [
    "  ; Copy resources",
    "  {{#each resources_dirs}}",
    '    CreateDirectory "$INSTDIR\\\\{{this}}"',
    "  {{/each}}",
    "  {{#each resources}}",
    '    File /a "/oname={{this.[1]}}" "{{no-escape @key}}"',
    "  {{/each}}",
  ].join("\n");
  const newResourceCopy = [
    "  ; Copy resources through VisualTeX hooks, which list every written file",
    "  ; in installed-files.txt (ONNX Runtime lands next to the program).",
    "  {{#each resources_dirs}}",
    '    !insertmacro VisualTeXCreateBundledResourceDirectory "{{this}}"',
    "  {{/each}}",
    "  {{#each resources}}",
    '    !insertmacro VisualTeXInstallBundledResource "{{this.[1]}}" "{{no-escape @key}}"',
    "  {{/each}}",
  ].join("\n");
  if (!template.includes(oldResourceCopy)) {
    throw new Error(
      "The Tauri NSIS resource copy block changed unexpectedly; refusing an installer whose installed-files list cannot be verified",
    );
  }
  template = template.replace(oldResourceCopy, newResourceCopy);

  // The sidecars are listed in installed-files.txt like the resources (hooks.nsh
  // VisualTeXRecordInstalledFile): the next version deletes what only this one wrote.
  const oldBinaryCopy = [
    "  ; Copy external binaries",
    "  {{#each binaries}}",
    '    File /a "/oname={{this}}" "{{no-escape @key}}"',
    "  {{/each}}",
  ].join("\n");
  const newBinaryCopy = [
    "  ; Copy external binaries, listed like the resources",
    "  {{#each binaries}}",
    '    File /a "/oname={{this}}" "{{no-escape @key}}"',
    '    !insertmacro VisualTeXRecordInstalledFile "{{this}}"',
    "  {{/each}}",
  ].join("\n");
  if (!template.includes(oldBinaryCopy)) {
    throw new Error(
      "The Tauri NSIS external binary copy block changed unexpectedly; the installed-files list would miss the sidecars",
    );
  }
  template = template.replace(oldBinaryCopy, newBinaryCopy);

  // The uninstaller's first page: Tauri's "delete app data" box becomes "settings
  // and formula documents", off. Caches, the OCR models, old OCR environments and
  // everything else go anyway; remove_visualtex_leftovers.ps1 (hooks.nsh
  // PREUNINSTALL) does it, so Tauri's own deletion of the app-data folders goes.
  const oldConfirmBoxes = [
    "  IntOp $5 100 * $2",
    "  IntOp $6 400 * $2",
    "  IntOp $7 25 * $2",
    "  IntOp $4 $4 / 96",
    "  IntOp $5 $5 / 96",
    "  IntOp $6 $6 / 96",
    "  IntOp $7 $7 / 96",
    "  System::Call 'user32::CreateWindowEx(i r3, w \"${__NSD_CheckBox_CLASS}\", w \"$(deleteAppData)\", i ${__NSD_CheckBox_STYLE}, i r4, i r5, i r6, i r7, p r1, i0, i0, i0) i .s'",
    "  Pop $DeleteAppDataCheckbox",
    "  SendMessage $HWNDPARENT ${WM_GETFONT} 0 0 $1",
    "  SendMessage $DeleteAppDataCheckbox ${WM_SETFONT} $1 1",
    "FunctionEnd",
    "!define MUI_PAGE_CUSTOMFUNCTION_LEAVE un.ConfirmLeave",
    "Function un.ConfirmLeave",
    "  SendMessage $DeleteAppDataCheckbox ${BM_GETCHECK} 0 0 $DeleteAppDataCheckboxState",
    "FunctionEnd",
  ].join("\n");
  const newConfirmBoxes = [
    "  IntOp $5 100 * $2",
    "  IntOp $6 460 * $2",
    "  IntOp $7 25 * $2",
    "  IntOp $4 $4 / 96",
    "  IntOp $5 $5 / 96",
    "  IntOp $6 $6 / 96",
    "  IntOp $7 $7 / 96",
    "  System::Call 'user32::CreateWindowEx(i r3, w \"${__NSD_CheckBox_CLASS}\", w \"${VISUALTEX_UNINSTALL_REMOVE_SETTINGS_LABEL}\", i ${__NSD_CheckBox_STYLE}, i r4, i r5, i r6, i r7, p r1, i0, i0, i0) i .s'",
    "  Pop $DeleteAppDataCheckbox",
    "  SendMessage $HWNDPARENT ${WM_GETFONT} 0 0 $1",
    "  SendMessage $DeleteAppDataCheckbox ${WM_SETFONT} $1 1",
    "FunctionEnd",
    "!define MUI_PAGE_CUSTOMFUNCTION_LEAVE un.ConfirmLeave",
    "Function un.ConfirmLeave",
    "  SendMessage $DeleteAppDataCheckbox ${BM_GETCHECK} 0 0 $DeleteAppDataCheckboxState",
    "FunctionEnd",
  ].join("\n");
  if (!template.includes(oldConfirmBoxes)) {
    throw new Error("The Tauri NSIS uninstall confirmation page changed unexpectedly; the settings choice cannot be relabelled");
  }
  template = template.replace(oldConfirmBoxes, newConfirmBoxes);

  const oldAppDataRemoval = [
    "    SetShellVarContext current",
    '    RmDir /r "$APPDATA\\${BUNDLEID}"',
    '    RmDir /r "$LOCALAPPDATA\\${BUNDLEID}"',
  ].join("\n");
  const newAppDataRemoval = [
    "    ; VisualTeX: the app-data folders hold settings and formula documents besides caches;",
    "    ; remove_visualtex_leftovers.ps1 removes what the first page chose (hooks.nsh PREUNINSTALL)",
  ].join("\n");
  if (!template.includes(oldAppDataRemoval)) {
    throw new Error("The Tauri NSIS app-data removal changed unexpectedly; it would delete settings and formula documents");
  }
  template = template.replace(oldAppDataRemoval, newAppDataRemoval);

  const output = resolve(
    targetRoot ?? resolve("src-tauri", "target"),
    "nsis-template",
    "visualtex-installer.nsi",
  );
  mkdirSync(dirname(output), { recursive: true });
  writeFileSync(output, template, "utf8");
  console.log(`Prepared verified VisualTeX NSIS template: ${output}`);
}

function releaseArguments(args) {
  const result = [];
  for (let index = 0; index < args.length; index += 1) {
    const argument = args[index];
    if (argument === "--debug" || argument === "-d") {
      throw new Error("VisualTeX Windows installer builds must use release mode");
    }
    if (argument === "--no-bundle") continue;
    if (argument === "--bundles" || argument === "-b") {
      index += 1;
      continue;
    }
    if (argument.startsWith("--bundles=")) continue;
    result.push(argument);
  }
  return result;
}

const npm = process.platform === "win32" ? "npm.cmd" : "npm";
const tauri = process.platform === "win32" ? "tauri.cmd" : "tauri";
const node = process.execPath;
const powershell = process.platform === "win32" ? windowsPowerShellPath() : "powershell";
if (process.argv.includes("--prepare-nsis-template-only")) {
  if (process.platform !== "win32") {
    throw new Error("VisualTeX NSIS template preparation is Windows-only");
  }
  preparePatchedNsisTemplate();
  process.exit(0);
}
const forwarded = releaseArguments(process.argv.slice(2));

if (process.platform !== "win32") {
  run(npm, ["run", "build:desktop"]);
  run(node, ["scripts/verify_frontend_dist.mjs"]);
  run(tauri, ["build", ...forwarded]);
  process.exit(0);
}

// In-app updates check signatures against the key compiled into the program (src-tauri/update-public-key.txt,
// the .pub file `tauri signer generate` writes; VISUALTEX_UPDATE_PUBLIC_KEY for a test build). A build without
// one could never update itself, so it stops here, before anything is cleaned.
const updateKeyFile = resolve("src-tauri", "update-public-key.txt");
const updateKey =
  (process.env.VISUALTEX_UPDATE_PUBLIC_KEY ?? "").trim() ||
  (existsSync(updateKeyFile) ? readFileSync(updateKeyFile, "utf8").trim() : "");
if (!updateKey && process.env.VISUALTEX_ALLOW_NO_UPDATE_KEY !== "1") {
  throw new Error(
    "No update key: put the release key's .pub content into src-tauri/update-public-key.txt, or set VISUALTEX_UPDATE_PUBLIC_KEY for a test build (VISUALTEX_ALLOW_NO_UPDATE_KEY=1 builds without in-app updates)",
  );
}

const targetRoot = resolve("src-tauri", "target");
const powershellEnvironment =
  process.platform === "win32"
    ? windowsPowerShellEnvironment(process.env)
    : process.env;

// 1. Remove only stale outputs.
run(node, ["scripts/clean_windows_release_outputs.mjs"]);

// 2. Prepare the exact Tauri-version NSIS template and native bundle inputs
// (ONNX Runtime included: scripts/prepare_onnxruntime.mjs).
preparePatchedNsisTemplate();
run(npm, ["run", "build:bundle"]);

// 3. Build the main frontend exactly once, then validate every referenced asset
// before Tauri build.rs/codegen is allowed to execute.
run(npm, ["run", "build:desktop"]);
run(node, ["scripts/verify_frontend_dist.mjs"]);

// 4. Build the Rust application without bundling. beforeBuildCommand performs
// validation only and therefore cannot rebuild or replace dist.
run(
  tauri,
  ["build", "--no-bundle", ...forwarded],
  {
    ...process.env,
    VISUALTEX_FRONTEND_PREBUILT: "1",
  },
);
const builtExecutable = resolve(targetRoot, "release", "visualtex.exe");
run(
  node,
  ["scripts/verify_embedded_frontend_assets.mjs", "--exe", builtExecutable],
);

// 5. Bundle directly with the verified custom NSIS template. This avoids
// depending on Tauri's ephemeral generated installer.nsi after makensis exits.
run(
  tauri,
  ["bundle", "--bundles", "nsis", ...forwarded],
  {
    ...process.env,
    VISUALTEX_FRONTEND_PREBUILT: "1",
  },
);

const baseConfig = JSON.parse(readFileSync(resolve("src-tauri", "tauri.conf.json"), "utf8"));
const version = String(baseConfig.version ?? "").trim();
if (!version) throw new Error("VisualTeX version is missing from tauri.conf.json");
const generatedInstaller = resolve(
  targetRoot,
  "release",
  "bundle",
  "nsis",
  `VisualTeX_${version}_x64-setup.exe`,
);
if (!existsSync(generatedInstaller)) {
  throw new Error(`Expected NSIS installer is missing: ${generatedInstaller}`);
}

// 6. Verify the installer and run the clean-directory installed-runtime smoke.
run(powershell, [
  "-NoProfile",
  "-ExecutionPolicy",
  "Bypass",
  "-File",
  "scripts/verify_windows_release_artifacts.ps1",
], powershellEnvironment);
if (process.env.VISUALTEX_SKIP_INSTALL_SMOKE !== "1") {
  run(powershell, [
    "-NoProfile",
    "-ExecutionPolicy",
    "Bypass",
    "-File",
    "scripts/test_windows_installed_release.ps1",
  ], powershellEnvironment);
}

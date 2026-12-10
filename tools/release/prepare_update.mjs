// The files of an in-app update, ready for the download server (publish_update.mjs puts them there): the installer
// with its signature, and latest.json, the signed manifest VisualTeX's updater reads
// (apps/shared/visualtex-backend/src/updater_common.rs): the version, its notes and the installer's address, size,
// SHA-256 and signature under each of the platform's targets. Windows: windows-x86_64, and windows-x86_64-noocr,
// which the no-OCR installs of 1.3.x still ask for (there is one installer now; they update to it). macOS:
// macos-aarch64 (the disk image the website offers). Everything is signed with the release key (`tauri signer`); the
// key's password comes from TAURI_SIGNING_PRIVATE_KEY_PASSWORD, or from password.dpapi beside the key (the password
// protected with Windows' DPAPI for the user who made the key: that Windows account only). At the end the folder is
// checked exactly as the updater checks what it downloads (cargo test the_release_folder_checks_out, in this
// computer's app: apps/windows on Windows, apps/macos on a Mac; either checks both platforms' folders), with the
// update key the program is built with.
//
// From the repository root:
//   node tools/release/prepare_update.mjs --platform <windows|macos> --installer <file> --out <new folder>
//     [--key <release key file>] [--notes <release notes file>] [--release-page <url>] [--version <x.y.z>]
//     [--downloads <base url>]
// The installer is VisualTeX_<version>_x64-setup.exe (Windows) or VisualTeX_<version>_aarch64.dmg (macOS). The key is
// VISUALTEX_RELEASE_KEY's (the user environment variable the key's maker set) unless given; the version is the
// platform's tauri.conf.json's unless given. --downloads puts another server's address in the manifest (a test
// server; the updater then reads the manifest from VISUALTEX_UPDATE_MANIFEST_URL).
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { copyFileSync, createReadStream, existsSync, mkdirSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";
import { basename, dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), "..", "..");
/** Where the updater looks (updater_common.rs DOWNLOADS); installers must be on the same server. */
const DOWNLOADS = "https://download.visualtex.pauljianliao.com/visualtex-downloads";
const MANIFEST_FORMAT = "visualtex-update-1";
const PLATFORMS = {
  windows: { installer: (version) => `VisualTeX_${version}_x64-setup.exe`, targets: ["windows-x86_64", "windows-x86_64-noocr"] },
  macos: { installer: (version) => `VisualTeX_${version}_aarch64.dmg`, targets: ["macos-aarch64"] },
};

function fail(message) {
  console.error(`prepare_update: ${message}`);
  process.exit(1);
}

function options(argv) {
  const known = new Set(["--platform", "--installer", "--key", "--out", "--notes", "--release-page", "--version", "--downloads"]);
  const values = {};
  for (let i = 0; i < argv.length; i += 2) {
    if (!known.has(argv[i]) || argv[i + 1] === undefined) fail(`unknown or empty option ${argv[i]}`);
    values[argv[i].slice(2)] = argv[i + 1];
  }
  for (const name of ["platform", "installer", "out"]) if (!values[name]) fail(`--${name} is required`);
  if (!PLATFORMS[values.platform]) fail(`--platform is windows or macos, not ${values.platform}`);
  return values;
}

/** The release key: VISUALTEX_RELEASE_KEY, from this process or (Windows) from the user's settings. */
function defaultKey() {
  if (process.env.VISUALTEX_RELEASE_KEY) return process.env.VISUALTEX_RELEASE_KEY;
  if (process.platform === "win32") {
    const result = spawnSync("powershell", ["-NoProfile", "-NonInteractive", "-Command", "[Environment]::GetEnvironmentVariable('VISUALTEX_RELEASE_KEY', 'User')"], {
      encoding: "utf8",
    });
    const key = (result.stdout ?? "").trim();
    if (key) return key;
  }
  return fail("no release key: give --key or set VISUALTEX_RELEASE_KEY");
}

/** The key's password: the environment's, else password.dpapi beside the key (DPAPI, the Windows user who made it). */
function keyPassword(keyPath) {
  if (process.env.TAURI_SIGNING_PRIVATE_KEY_PASSWORD) return process.env.TAURI_SIGNING_PRIVATE_KEY_PASSWORD;
  const protectedFile = join(dirname(keyPath), "password.dpapi");
  if (!existsSync(protectedFile) || process.platform !== "win32") {
    fail("no key password: set TAURI_SIGNING_PRIVATE_KEY_PASSWORD, or run this on the Windows account whose password.dpapi lies beside the key");
  }
  const script =
    "$s = (Get-Content -Raw -LiteralPath $env:VISUALTEX_KEY_PASSWORD_FILE).Trim() | ConvertTo-SecureString; " +
    "[Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($s))";
  const result = spawnSync("powershell", ["-NoProfile", "-NonInteractive", "-Command", script], {
    env: { ...process.env, VISUALTEX_KEY_PASSWORD_FILE: protectedFile },
    encoding: "utf8",
  });
  const password = (result.stdout ?? "").trim();
  if (result.status !== 0 || !password) fail(`password.dpapi could not be read (only the Windows user who made it can): ${(result.stderr ?? "").trim()}`);
  return password;
}

/** This computer's app (its Tauri CLI signs, its Rust tests check). */
const APP = process.platform === "win32" ? "windows" : process.platform === "darwin" ? "macos" : fail("run this on Windows or a Mac");
const APP_DIR = join(ROOT, "apps", APP);

/** `tauri signer sign`: writes FILE.sig (base64 of the minisign signature text) and returns it. */
function sign(file, keyPath, password) {
  const cli = join(APP_DIR, "node_modules", "@tauri-apps", "cli", "tauri.js");
  if (!existsSync(cli)) fail(`no Tauri CLI at ${cli} (npm ci in apps/${APP})`);
  // (a key given in the environment would be taken instead of the file)
  const { TAURI_SIGNING_PRIVATE_KEY: _ignored, ...environment } = process.env;
  const result = spawnSync(process.execPath, [cli, "signer", "sign", "--private-key-path", keyPath, file], {
    env: { ...environment, TAURI_SIGNING_PRIVATE_KEY_PASSWORD: password },
    encoding: "utf8",
  });
  if (result.status !== 0 || !existsSync(`${file}.sig`)) fail(`signing ${basename(file)} failed: ${(result.stderr || result.stdout || "").trim()}`);
  return readFileSync(`${file}.sig`, "utf8").trim();
}

function sha256(file) {
  return new Promise((done, failed) => {
    const hash = createHash("sha256");
    createReadStream(file)
      .on("data", (chunk) => hash.update(chunk))
      .on("end", () => done(hash.digest("hex")))
      .on("error", failed);
  });
}

const args = options(process.argv.slice(2));
const platform = PLATFORMS[args.platform];
const downloads = (args.downloads ?? DOWNLOADS).replace(/\/+$/, "");
const version =
  args.version ?? JSON.parse(readFileSync(join(ROOT, "apps", args.platform, "src-tauri", "tauri.conf.json"), "utf8")).version;
if (!/^\d+\.\d+\.\d+$/.test(version)) fail(`version ${version} is not x.y.z`);
const keyPath = resolve(args.key ?? defaultKey());
if (!existsSync(keyPath)) fail(`no key file ${keyPath}`);
if (args.notes && !existsSync(resolve(args.notes))) fail(`no notes file ${resolve(args.notes)}`);
const out = resolve(args.out);
if (existsSync(out) && readdirSync(out).length) fail(`${out} is not empty`);
mkdirSync(out, { recursive: true });

const installer = { path: resolve(args.installer), name: platform.installer(version) };
if (!existsSync(installer.path)) fail(`no installer ${installer.path}`);
if (basename(installer.path) !== installer.name) fail(`the installer must be named ${installer.name} (it is ${basename(installer.path)})`);

const password = keyPassword(keyPath);
const copy = join(out, installer.name);
copyFileSync(installer.path, copy);
const asset = {
  url: `${downloads}/releases/v${version}/${installer.name}`,
  size: statSync(copy).size,
  sha256: await sha256(copy),
  signature: sign(copy, keyPath, password),
};
console.log(`${installer.name}: ${asset.size} bytes, sha256 ${asset.sha256}, signed`);
const platforms = Object.fromEntries(platform.targets.map((target) => [target, { ...asset }]));

const manifest = {
  product: "VisualTeX",
  version,
  name: `VisualTeX ${version}`,
  notes: args.notes ? readFileSync(resolve(args.notes), "utf8").replace(/\r\n/g, "\n").trim() : "",
  pub_date: new Date().toISOString(),
  release_page: args["release-page"] ?? `https://github.com/paulhe666/visualtex/releases/tag/v${version}`,
  platforms,
};
const manifestFile = join(out, "manifest.json");
writeFileSync(manifestFile, `${JSON.stringify(manifest, null, 2)}\n`);
const envelope = {
  format: MANIFEST_FORMAT,
  manifest: readFileSync(manifestFile).toString("base64"),
  signature: sign(manifestFile, keyPath, password),
};
// (manifest.json stays as the readable copy; its signature is in latest.json)
rmSync(`${manifestFile}.sig`);
writeFileSync(join(out, "latest.json"), `${JSON.stringify(envelope, null, 2)}\n`);
console.log(`latest.json: VisualTeX ${version} for ${args.platform}, signed`);

// The updater's own check of what it would download, with the key the program is built with.
console.log("checking the folder as the updater does (the_release_folder_checks_out) ...");
const environment = {
  ...process.env,
  VISUALTEX_RELEASE_DIR: out,
  VISUALTEX_RELEASE_VERSION: version,
  VISUALTEX_RELEASE_PLATFORM: args.platform,
  NO_PROXY: "127.0.0.1,localhost",
};
if (args.downloads) environment.VISUALTEX_UPDATE_MANIFEST_URL = `${downloads}/updates/${args.platform}/latest.json`;
const check =
  APP === "windows"
    ? // (the Windows Rust test runner gives the test program the manifest it needs; its own target folder)
      spawnSync(
        process.execPath,
        [join(APP_DIR, "scripts", "run_windows_rust_tests.mjs"), "the_release_folder_checks_out", "--", "--ignored", "--nocapture"],
        {
          cwd: APP_DIR,
          env: { ...environment, CARGO_TARGET_DIR: process.env.CARGO_TARGET_DIR ?? join(APP_DIR, ".cache", "target-release-check") },
          stdio: "inherit",
        },
      )
    : spawnSync(
        "cargo",
        ["test", "--manifest-path", join(APP_DIR, "src-tauri", "Cargo.toml"), "--lib", "the_release_folder_checks_out", "--", "--ignored", "--nocapture"],
        { cwd: APP_DIR, env: environment, stdio: "inherit" },
      );
if (check.status !== 0) fail("the folder did not pass the updater's check (wrong key, or a file changed)");
console.log(`ready: ${out} (publish it with tools/release/publish_update.mjs)`);

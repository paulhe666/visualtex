// Puts Microsoft's ONNX Runtime 1.24.4 (DirectML build) into src-tauri/resources/onnxruntime/ for the local OCR
// engine (apps/shared/visualtex-ocr, loaded at run time from the folder of visualtex.exe):
//   onnxruntime.dll, onnxruntime_providers_shared.dll  from NuGet Microsoft.ML.OnnxRuntime.DirectML 1.24.4
//   DirectML.dll                                       from NuGet Microsoft.AI.DirectML 1.15.4 (bin/x64-win)
// The packages come from api.nuget.org (HTTPS_PROXY is honoured through curl) and are kept in a cache
// (VISUALTEX_ORT_CACHE, else %LOCALAPPDATA%\VisualTeXBuildCache\onnxruntime, else the temp folder). Every package
// and every extracted file is checked against the SHA-256 pinned below; files that already match are left alone.
// onnxruntime.dll also needs the Visual C++ runtime, which a clean Windows does not have. Its four files come from
// the newest Visual Studio on the build machine (VC\Redist, the files Microsoft lets programs ship).
// tauri.windows.conf.json installs all of them next to visualtex.exe.
//   node scripts/prepare_onnxruntime.mjs [--out <folder>] [--cache <folder>]
import { fileURLToPath } from "node:url";
import { copyFileSync, existsSync, readFileSync, readdirSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import process from "node:process";
import { prepareNuGetFiles } from "./onnxruntime_nuget.mjs";

const PACKAGES = [
  {
    id: "microsoft.ml.onnxruntime.directml",
    version: "1.24.4",
    size: 12_458_649,
    sha256: "57e9f11b73437bef7a309496135d4c1f96b1a8e9ddba60013fa27bfc1d788681",
    files: [
      {
        entry: "runtimes/win-x64/native/onnxruntime.dll",
        name: "onnxruntime.dll",
        size: 17_328_152,
        sha256: "e7eedec6a6f26dc39dc948276a75ef6d2bee3fff944d874ceed0bbd3b97bff40",
      },
      {
        entry: "runtimes/win-x64/native/onnxruntime_providers_shared.dll",
        name: "onnxruntime_providers_shared.dll",
        size: 22_040,
        sha256: "265c8daf29637cb259cac8be9f08f2cd45f3883f0f0e4949cbfddd5b4cbec3b6",
      },
    ],
  },
  {
    id: "microsoft.ai.directml",
    version: "1.15.4",
    size: 202_292_617,
    sha256: "4e7cb7ddce8cf837a7a75dc029209b520ca0101470fcdf275c1f49736a3615b9",
    files: [
      {
        entry: "bin/x64-win/DirectML.dll",
        name: "DirectML.dll",
        size: 18_527_776,
        sha256: "9c9e6d822561c6c41b90e6994b3e8857cf1d66dbfb1e0c4c799c7c89b4e92da1",
      },
    ],
  },
];

// onnxruntime.dll 1.24.4 is linked with toolset 14.44; the runtime must not be older than that.
const VC_RUNTIME_MINIMUM = [14, 44];
const VC_RUNTIME_FILES = ["msvcp140.dll", "msvcp140_1.dll", "vcruntime140.dll", "vcruntime140_1.dll"];

function folders(path) {
  if (!existsSync(path)) return [];
  return readdirSync(path, { withFileTypes: true }).filter((entry) => entry.isDirectory()).map((entry) => entry.name);
}

function compareVersions(left, right) {
  for (let index = 0; index < Math.max(left.length, right.length); index += 1) {
    const difference = (left[index] ?? 0) - (right[index] ?? 0);
    if (difference !== 0) return difference;
  }
  return 0;
}

function prepareVcRuntime(out) {
  const found = [];
  for (const programs of [process.env.ProgramFiles, process.env["ProgramFiles(x86)"]].filter(Boolean)) {
    const studio = join(programs, "Microsoft Visual Studio");
    for (const year of folders(studio)) {
      for (const edition of folders(join(studio, year))) {
        const redist = join(studio, year, edition, "VC", "Redist", "MSVC");
        for (const name of folders(redist).filter((entry) => /^\d+(\.\d+)+$/.test(entry))) {
          for (const crt of folders(join(redist, name, "x64")).filter((entry) => /^Microsoft\.VC14\d\.CRT$/.test(entry))) {
            const folder = join(redist, name, "x64", crt);
            if (VC_RUNTIME_FILES.every((file) => existsSync(join(folder, file)))) {
              found.push({ folder, name, version: name.split(".").map(Number) });
            }
          }
        }
      }
    }
  }
  const newest = found.sort((left, right) => compareVersions(right.version, left.version))[0];
  if (!newest || compareVersions(newest.version, VC_RUNTIME_MINIMUM) < 0) {
    throw new Error(`No Visual C++ x64 runtime ${VC_RUNTIME_MINIMUM.join(".")} or newer below Microsoft Visual Studio\\*\\*\\VC\\Redist\\MSVC`);
  }
  for (const file of VC_RUNTIME_FILES) {
    const source = join(newest.folder, file);
    const target = join(out, file);
    if (existsSync(target) && readFileSync(target).equals(readFileSync(source))) {
      console.log(`${file}: up to date`);
    } else {
      copyFileSync(source, target);
      console.log(`${file}: copied from Visual C++ runtime ${newest.name}`);
    }
  }
}

function option(name) {
  const index = process.argv.indexOf(name);
  return index >= 0 ? process.argv[index + 1] : undefined;
}

const projectRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const out = resolve(option("--out") ?? join(projectRoot, "src-tauri", "resources", "onnxruntime"));
const cache = option("--cache") ?? process.env.VISUALTEX_ORT_CACHE ??
  (process.env.LOCALAPPDATA ? join(process.env.LOCALAPPDATA, "VisualTeXBuildCache", "onnxruntime") : undefined);

await prepareNuGetFiles({ packages: PACKAGES, out, cache });
prepareVcRuntime(out);

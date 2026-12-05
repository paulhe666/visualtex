// Puts Microsoft's ONNX Runtime 1.24.4 for macOS arm64 (with the CoreML execution provider) into
// src-tauri/resources/onnxruntime/libonnxruntime.1.24.4.dylib for the local OCR engine
// (apps/shared/visualtex-ocr, loaded at run time from Contents/Frameworks).
// Source: NuGet Microsoft.ML.OnnxRuntime 1.24.4, runtimes/osx-arm64/native/libonnxruntime.dylib - Microsoft's own
// build, the same library as the release archive onnxruntime-osx-arm64-1.24.4.tgz (its install name is
// @rpath/libonnxruntime.1.24.4.dylib). The GitHub release download (github.com/microsoft/onnxruntime) was not
// reachable when this was set up, api.nuget.org is. HTTPS_PROXY is honoured through curl; the package is cached
// (VISUALTEX_ORT_CACHE, else ~/Library/Caches/VisualTeXBuildCache/onnxruntime, else the temp folder) and checked
// against the SHA-256 pinned below, the dylib too. tauri.macos.conf.json (bundle.macOS.frameworks) copies it into
// Contents/Frameworks, where codesign signs it with the app.
//   node scripts/prepare_onnxruntime.mjs [--out <folder>] [--cache <folder>]
import { fileURLToPath } from "node:url";
import { homedir } from "node:os";
import { dirname, join, resolve } from "node:path";
import process from "node:process";
import { prepareNuGetFiles } from "./onnxruntime_nuget.mjs";

const PACKAGES = [
  {
    id: "microsoft.ml.onnxruntime",
    version: "1.24.4",
    size: 125_194_303,
    sha256: "4b978d5065b85e7004b6c6f60ca494bd978fbe6836cbf0a0b52d82b61ab99638",
    files: [
      {
        entry: "runtimes/osx-arm64/native/libonnxruntime.dylib",
        name: "libonnxruntime.1.24.4.dylib",
        size: 35_451_632,
        sha256: "0db33e160224e480c17932799d1dfaea59853b8e722b57bf61932c87e03586f0",
      },
    ],
  },
];

function option(name) {
  const index = process.argv.indexOf(name);
  return index >= 0 ? process.argv[index + 1] : undefined;
}

const projectRoot = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const out = resolve(option("--out") ?? join(projectRoot, "src-tauri", "resources", "onnxruntime"));
const cache = option("--cache") ?? process.env.VISUALTEX_ORT_CACHE ??
  (process.platform === "darwin" ? join(homedir(), "Library", "Caches", "VisualTeXBuildCache", "onnxruntime") : undefined);

await prepareNuGetFiles({ packages: PACKAGES, out, cache });

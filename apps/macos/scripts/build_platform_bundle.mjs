import { spawnSync } from "node:child_process";

function run(command, args) {
  const result = spawnSync(command, args, {
    stdio: "inherit",
    shell: false,
  });
  if (result.error) throw result.error;
  if (result.status !== 0) {
    throw new Error(`${command} ${args.join(" ")} failed with ${result.status}`);
  }
}

run("node", ["scripts/verify_macos_offline_addins.mjs"]);
// ONNX Runtime for the local OCR engine (bundled into Contents/Frameworks); first, because the app
// crate's build script checks the bundled frameworks exist (the cargo test below builds it).
run("node", ["scripts/prepare_onnxruntime.mjs"]);
if (process.platform === "darwin") {
  // (first: the app's crate bundles the input method as a resource, and its build script
  // wants the folder there)
  run("node", ["scripts/build_macos_input_method.mjs"]);
}
if (process.platform === "darwin") {
  // Use the same validator as the install/status commands. The standalone
  // package checker can pass while Rust still expects an older VBA revision.
  run("cargo", [
    "test", "--manifest-path", "src-tauri/Cargo.toml", "--lib",
    "packaged_office_artifacts_pass_the_real_installer_validator",
  ]);
}
run("npm", ["run", "build:desktop"]);

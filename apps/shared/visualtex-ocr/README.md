# visualtex-ocr

VisualTeX's OCR engine: the MathCraft OCR models (MathCraft-Models v2.0.0, int8) on ONNX Runtime, with the
pipeline ported from `mathcraft_ocr` 0.3.4 (commit 046063f) and VisualTeX's own rules, plus the app-facing `service`
layer both VisualTeX apps use. One algorithm for every capture: the mixed reading (`Engine::recognize_mixed`).
`recognize_formula` returns the same reading; the formula entry of the apps inserts its formula rows.

Images are `ndarray::Array3<u8>` in height x width x channels order.

## Modules

The mixed reading is `src/pipeline/`, one module per stage, run in order by `pipeline/mod.rs` (`Ocr::read`):

| Stage | Module |
|---|---|
| 1 prepare: two polarities in one capture (`regions`: crop to the canvas inside an empty frame, dark regions inverted), polarity, image preparation (`prep`, `flatten`), cut-off edge text cleared (`edges`); 2 detect formulas; 7 layout | `pipeline/mod.rs` |
| 3 one display formula or a page; display lines (text on a line of its own stays text) | `pipeline/display.rs` |
| 4 a one-display capture read whole, with its equation number as `\tag{..}` | `pipeline/whole.rs` |
| 5 the page's formula boxes, Chinese runs inside them as `\text{}` | `pipeline/formulas.rs`, `pipeline/chinese.rs` |
| 6 text lines around the formulas | `pipeline/text.rs` |

Algorithms the stages call: `rows` (row split), `formula_lines` (crops, batched reading, row merge, compilable
LaTeX), `cjk` (Chinese runs, placeholders matched by place), `equation_numbers`, `rules` (LaTeX clean-ups: modern font
commands, braced accent arguments, dotless letters, full stops, thin-space commas, lone scripts), `layout` (formula/text
conflicts, labels, line grouping, two-column evidence, reading order, Markdown), `latex` (quality flags). Models:
`formula_det` (YOLO11 detector), `formula_rec` (encoder, cross-K/V projection, decoder step), `text_det` (PP-OCRv5 DB,
with its OpenCV/Clipper post-processing), `text_rec`, `tokenizer`; `models` (manifest, verification), `runtime` (ORT
environment and sessions), `resize`, `image_io`, `imgops`, `polarity`, `ink`.

Recogniser batch size: 8 (`formula_rec::BATCH_SIZE`) on every device unless `EngineOptions::batch_size` says
otherwise; int8 results depend on the batch, so it is not picked per machine.

## Measuring

Rules are kept only when they are worth it on the benches, on the CPU and on the GPU (DirectML): the mixed bench (200
pages), Kardar (793 formulas), the small-capture bench (84 formula screenshots) and the edge set (82 captures with
cut-off text). Benches, runners, scorers, ablation tools and results live in the OCR bench workspace on the PC
(`claude-work/vtx-ocr-bench`, `PROGRESS.md`), not in this repository. `bin/vtx-ocr` is the CLI the runners call:
`vtx-ocr [--profile formula|mixed] [--device cpu|dml[:N]|coreml] [--models DIR] [--batch N] [--json] image...`.

## Cargo features

No default features. The apps choose:

- Windows: `load-dynamic`, `directml`, `service`, `download`.
- macOS: `load-dynamic`, `service`, `download` (CPU only: Core ML is slower than the CPU for every model and reads the
  recognisers wrongly, measured 2026-11-30; the `coreml` feature stays for measurements).

| Feature | Meaning |
|---|---|
| `load-dynamic` | links nothing; ONNX Runtime is loaded at run time (`ORT_DYLIB_PATH`, `ort::init_from(path)`, else the default library name) |
| `directml`, `coreml` | GPU execution providers (forwarded to ort) |
| `service` | the `service` module (adds `zip`) |
| `download` | `service::download_pack` (adds `reqwest` 0.13 with rustls and `tokio`, the versions the apps use) |
| `download-binaries` | development only: ort downloads pyke's prebuilt ONNX Runtime at build time; never in the app |

The ort version is pinned to `=2.0.0-rc.15` (API level 22). ort allows only one `Environment` per process;
`runtime::environment()` shares it across all sessions. The apps ship Microsoft's ONNX Runtime 1.24.4 (the DirectML
build on Windows).

## App integration

### Models

One download, the model pack `VisualTeX-OCR-MathCraft-int8-v1.zip` (`service::pack::PACK_*`):

- URL `https://download.visualtex.pauljianliao.com/ocr-models/mathcraft-int8/VisualTeX-OCR-MathCraft-int8-v1.zip`
- sha256 `ee5c7ef3dbb38fb624189dac6a7d6a60cd9b282cdc16919215b06da105d116c3`, 63,550,079 bytes (79.5 MB unpacked).
- Content: `pack.json` plus the four upstream model folders exactly as MathCraft-Models v2.0.0 releases them, each with
  its `LICENSE` (layout and `pack.json` format: `src/service/pack.rs`).
- Built by `tools/make_model_pack.py MATHCRAFT_HOME OUT_DIR` (deterministic: the same input gives the same bytes;
  prints sha256 and size). After a rebuild with different bytes update `PACK_SHA256` and `PACK_SIZE`.
- Install folder: `<app data>/ocr-models/mathcraft-int8` (`PACK_INSTALL_DIR`): Windows
  `%LOCALAPPDATA%\VisualTeXData\ocr-models\mathcraft-int8`, macOS
  `~/Library/Application Support/com.visualtex.studio/ocr-models/mathcraft-int8`. The installed folder has upstream's
  cache layout (`<root>/<model-id>/<file>`), so it is also a `MATHCRAFT_HOME`.

### Service API (`visualtex_ocr::service`, feature `service`)

```rust
use visualtex_ocr::service::{self, LocalOcr, LocalOcrOptions, OcrMode, OcrOutput, ServiceError};
use visualtex_ocr::{Device, Gpu, Stage};

// App start (load-dynamic): load Microsoft's ONNX Runtime next to the exe, with a clear error.
service::load_onnxruntime(&exe_dir.join("onnxruntime.dll"))?;   // macOS: libonnxruntime.dylib
// One LocalOcr in the app state (Send + Sync). Nothing loads yet.
let ocr = LocalOcr::new(&models_root, LocalOcrOptions {
    device: Device::Gpu(Gpu::DirectMl(0)),   // or Device::Cpu, Device::Gpu(Gpu::CoreMl)
    ..Default::default()
});

// Blocking calls: run them in spawn_blocking, never on the async runtime.
ocr.warmup()?;                                           // background, after start-up -> OcrStatus
// Both modes get the same mixed reading; the mode only says where the caller puts it
// (OcrMode::Formula: formula editor, Anywhere, Office, silent OCR, MCP; OcrMode::Document: document mode).
let out: OcrOutput = ocr.recognize(bytes, "png", OcrMode::Document, |stage: Stage| emit(stage.as_str()))?;
ocr.cancel();                                            // any thread; running + queued -> OCR_CANCELLED
ocr.set_device(Device::Cpu)?;                            // applied before the next request
ocr.unload()?;                                           // before install_pack / remove
let status = ocr.status();                               // non-blocking snapshot (serde)

// Model pack (blocking, file system only).
let st = service::verify(&models_root);                  // PackStatus { installed, ready, pack, missing, corrupt }
let info = service::install_pack(&zip, &models_root)?;   // PackInfo
service::remove(&models_root)?;                          // Ok(false) if nothing was installed

// Download (feature `download`, async).
let cancel = std::sync::Arc::new(service::DownloadCancel::new());
service::download_pack(service::PACK_URL, service::PACK_SHA256, &dest_zip, |p| emit_progress(p), &cancel).await?;

// Old Python/Paddle OCR data (first launch of the new version and the uninstaller).
let removed = service::remove_legacy_ocr_data(&service::windows_legacy_candidates(&appdata, &local, &profile, Some(&docs)));
```

- `OcrOutput` (serde camelCase): `markdown` (the merged text; the document entry inserts it), `formulas` (one LaTeX row
  per Markdown line: a formula-only line is its LaTeX without `$`, with `\tag{..}` for an equation number; a line with
  text is `\text{...}` runs around the inline formulas with `\ { } $ & # ^ _ % ~` escaped; empty lines dropped; derived
  from the blocks via `layout::merged_text_lines`, never by re-parsing the Markdown; the formula entry inserts these
  rows), `blocks` (kind, bbox, text, score, role, isFormula, isDisplay, lineId, readingOrder, column,
  confidenceFlags), `provider`, `elapsedMs`, `processedWidth`, `processedHeight`.
- Stages (serde kebab-case, `Stage::as_str`): `load-models` (first request only), `preprocess`, `detect`,
  `recognize-formulas`, `recognize-text`, `layout`. Cancellation is checked at each stage boundary; a long formula
  batch finishes its stage first.
- `OcrStatus` (serde camelCase): `modelsRoot`, `requestedDevice` (`cpu`, `directml:0`, `coreml`), `activeDevice`,
  `provider`, `loaded`, `busy`, `warmupMs`, `gpuFallbackReason`, `lastError`, `completedRequests`.
- GPU fallback: if the GPU sessions cannot be created (or ONNX Runtime fails while running on the GPU), the worker
  continues on the CPU, retries the request, and sets `gpuFallbackReason`; it stays on the CPU until the next
  `set_device`. Missing models never trigger a fallback (they give `OCR_MODELS_MISSING`).
- Errors: `ServiceError { code, message }`; codes `OCR_CANCELLED` (its `Display` is exactly `OCR_CANCELLED`, the apps'
  existing contract), `OCR_MODELS_MISSING`, `OCR_INVALID_IMAGE`, `OCR_ENGINE_FAILED`, `OCR_WORKER_STOPPED`,
  `OCR_PACK_INVALID`, `OCR_IO`, `OCR_DOWNLOAD_FAILED`, `OCR_CHECKSUM_MISMATCH`. Messages are English; the app
  translates by code.
- `install_pack` extracts into `.<name>.installing-*` next to the install folder, checks every file against the
  crate's manifest (`models::MODELS` + `MODEL_LICENSE_SHA256`; nothing extra, nothing missing, sizes from
  `pack.json`), then swaps folders (`.<name>.old-*` is deleted after the swap; on failure the old install stays).
  Leftovers of interrupted runs are removed by the next install/remove.
- `download_pack` writes `<dest>.part`, resumes it with HTTP Range, retries 3 times (not on HTTP 4xx), reports
  `DownloadProgress` (state, downloadedBytes, totalBytes, speedBytesPerSecond, etaSeconds, attempt, resumedFrom,
  error) at most every 500 ms plus each state change, keeps the `.part` on cancel, deletes it on a checksum mismatch,
  and renames only a verified file to `dest`. `download_pack_with_client` takes the app's own `reqwest::Client`
  (proxy settings).
- Legacy locations (full list in `src/service/legacy.rs`): Windows `%LOCALAPPDATA%\VisualTeXData\ocr-runtime`,
  `%APPDATA%\com.visualtex.studio\ocr-runtime`, the root in `%APPDATA%\VisualTeX\ocr-storage.json`, `VisualTeX-OCR`
  under `%APPDATA%`/`%LOCALAPPDATA%`/`%USERPROFILE%`/Documents; macOS
  `~/Library/Application Support/com.visualtex.studio/ocr-runtime`. Only folders that look like an old OCR root are
  deleted (VisualTeX marker, or `python/`/`venv/` + `cache/paddlex`, or `ocr-runtime` inside
  `com.visualtex.studio`/`VisualTeXData`); links and junctions are removed as links, never followed. The app deletes
  `ocr-storage.json` itself afterwards. Keep `%APPDATA%\com.visualtex.studio\ocr\` (online provider settings).

### Engine API (below the service)

```rust
use visualtex_ocr::{models, Device, Engine, EngineOptions, ImageInput, Profile, Stage};

let mut engine = Engine::new(&models_dir, EngineOptions { device: Device::Cpu, ..EngineOptions::default() });
engine.warmup(Profile::Mixed)?;
let m = engine.recognize_mixed(ImageInput::Bytes(&png_bytes))?;              // m.text, m.blocks
let m = engine.recognize_mixed_with(ImageInput::Path(&p), &|s: Stage| true);  // false = Error::Cancelled
```

- `warmup` checks the profile's files once (an error names the missing/corrupt files) and creates the sessions. On a
  GPU device each GPU session gets one small dummy run so the first request does not pay shader compilation.
- GPU placement: formula detector, text detector, text recogniser, formula encoder and cross-K/V projection on the
  GPU, decoder step on the CPU (its int8 attention fails on DirectML). GPU results differ slightly from the CPU's
  (int8 on DirectML); the benches are run on both.
- The stage callback only observes; `recognize_mixed` is `recognize_mixed_with(.., &|_| true)`.

## Licence and NOTICE

This crate is licensed AGPL-3.0-only, like VisualTeX.

It is derived from `mathcraft_ocr` in MathCraft-Models by SakuraMathcraft
(https://github.com/SakuraMathcraft/MathCraft-Models, GPL-3.0), following upstream commit 046063f
(`mathcraft_ocr` 0.3.4): image preprocessing, formula detection/recognition flow, line splitting and composition,
layout and text merging started as translations of that code. GPL-3.0 code may be combined with AGPL-3.0 code
(GPL-3.0 section 13); the combined work is distributed under the AGPL-3.0.

The models are not part of this crate or the VisualTeX installers; they are downloaded separately as the model pack
(the MathCraft-Models v2.0.0 release files, unchanged, with their licence files):

- `mathcraft-formula-rec-cpu-int8`: pix2text-mfr formula recogniser, MIT.
- `mathcraft-formula-det-cpu-int8`: pix2text-mfd formula detector, MIT as released; the weights are an Ultralytics
  YOLO11 model, whose code and weights are AGPL-3.0.
- `mathcraft-text-det`, `mathcraft-text-rec`: PaddleOCR PP-OCRv5 mobile detection/recognition (ONNX conversions),
  Apache-2.0.

ONNX Runtime (MIT, Microsoft) is shipped by the apps, not by this crate.

//! Command-line front end for benchmarking the engine on Windows/macOS/Linux.
//!
//! ```text
//! vtx-ocr [--profile formula|mixed] [--device cpu|dml[:N]|coreml] [--models DIR]
//!         [--batch N] [--json] image...
//! ```
//!
//! Both profiles run the same mixed reading; `formula` returns it as a formula result.
//!
//! Results go to stdout (text, or one JSON object per image with `--json`); timings go to stderr:
//! model check + session creation (+ GPU dummy runs) for the warm-up, then the time per image.
//! `--models` defaults to `$MATHCRAFT_HOME`, then upstream's default cache folder.

use std::path::PathBuf;
use std::process::ExitCode;
use std::time::Instant;

use serde_json::json;
use visualtex_ocr::models::{self, Profile};
use visualtex_ocr::{Device, Engine, EngineOptions, Gpu, ImageInput};

const USAGE: &str = "usage: vtx-ocr [--profile formula|mixed] [--device cpu|dml[:N]|coreml] [--models DIR] [--batch N] [--json] image...";

fn main() -> ExitCode {
    match run() {
        Ok(code) => code,
        Err(msg) => {
            eprintln!("vtx-ocr: {msg}");
            ExitCode::from(2)
        }
    }
}

fn run() -> Result<ExitCode, String> {
    let mut profile = Profile::Formula;
    let mut options = EngineOptions::default();
    let mut models_dir: Option<PathBuf> = None;
    let mut as_json = false;
    let mut images: Vec<PathBuf> = Vec::new();

    let mut args = std::env::args().skip(1);
    while let Some(arg) = args.next() {
        let mut value = |name: &str| args.next().ok_or_else(|| format!("{name} needs a value\n{USAGE}"));
        match arg.as_str() {
            "--profile" => {
                profile = match value("--profile")?.as_str() {
                    "formula" => Profile::Formula,
                    "mixed" => Profile::Mixed,
                    other => return Err(format!("unknown profile {other}")),
                }
            }
            "--device" => {
                let v = value("--device")?;
                options.device = match v.as_str() {
                    "cpu" => Device::Cpu,
                    "coreml" => Device::Gpu(Gpu::CoreMl),
                    "dml" => Device::Gpu(Gpu::DirectMl(0)),
                    s if s.starts_with("dml:") => Device::Gpu(Gpu::DirectMl(s[4..].parse().map_err(|_| format!("bad adapter index in {s}"))?)),
                    other => return Err(format!("unknown device {other}")),
                }
            }
            "--models" => models_dir = Some(PathBuf::from(value("--models")?)),
            "--batch" => options.batch_size = Some(value("--batch")?.parse().map_err(|_| "bad --batch".to_string())?),
            "--json" => as_json = true,
            "-h" | "--help" => {
                println!("{USAGE}");
                return Ok(ExitCode::SUCCESS);
            }
            s if s.starts_with("--") => return Err(format!("unknown option {s}\n{USAGE}")),
            _ => images.push(PathBuf::from(arg)),
        }
    }
    if images.is_empty() {
        return Err(USAGE.to_string());
    }
    let root = models_dir.or_else(models::upstream_user_models_dir).ok_or("no models folder; pass --models")?;

    let mut engine = Engine::new(root, options);
    let t = Instant::now();
    let report = engine.warmup(profile).map_err(|e| e.to_string())?;
    eprintln!(
        "warmup {} on {}: {:.0} ms (verify {:.0} ms, sessions {:.0} ms, gpu dummy runs {:.0} ms), batch {}",
        profile.name(),
        engine.options().device.provider_name(),
        t.elapsed().as_secs_f64() * 1e3,
        report.verify.as_secs_f64() * 1e3,
        report.load.as_secs_f64() * 1e3,
        report.gpu_dummy.as_secs_f64() * 1e3,
        engine.rec_batch_size(),
    );

    let mut failures = 0;
    let mut total = 0.0;
    for path in &images {
        let t = Instant::now();
        let input = ImageInput::Path(path);
        let result = match profile {
            Profile::Formula => engine.recognize_formula(input).map(|r| (r.text.clone(), r.to_json())),
            Profile::Mixed => engine.recognize_mixed(input).map(|r| (r.text.clone(), r.to_json())),
        };
        let ms = t.elapsed().as_secs_f64() * 1e3;
        total += ms;
        match result {
            Ok((text, value)) => {
                if as_json {
                    println!("{}", json!({"image": path.display().to_string(), "ms": ms, "result": value}));
                } else {
                    println!("== {}\n{text}", path.display());
                }
                eprintln!("{:>8.0} ms  {}", ms, path.display());
            }
            Err(e) => {
                failures += 1;
                eprintln!("{:>8.0} ms  {}: error: {e}", ms, path.display());
            }
        }
    }
    eprintln!("total {:.0} ms for {} images ({:.0} ms each)", total, images.len(), total / images.len() as f64);
    Ok(if failures == 0 { ExitCode::SUCCESS } else { ExitCode::FAILURE })
}

//! Runtime (spec section 9): the ONNX Runtime environment and session creation. Every model module
//! creates its sessions through [`session`], so the options live in one place. Session caching,
//! warm-up (9.2) and the profile orchestration of spec 8.1/8.2 live in [`crate::engine`], which
//! owns the model objects (and with them the sessions) per profile.
//!
//! Upstream (`adapters/common.py` `_session_options`): log level fatal; when the first provider is
//! CPU, `intra_op_num_threads = cpu_inference_threads()`; with DirectML `enable_mem_pattern = False`
//! and sequential execution; everything else ORT defaults (graph optimisation ALL, arena on).
//!
//! Upstream runs the int8 models only on the CPU. VisualTeX also runs them on the GPU (user
//! 2026-11-30); which model runs where is decided by the caller per model (measured on an RTX 5090
//! with DirectML: the formula detector, text detector, text recogniser and formula encoder agree
//! with the CPU; the int8 decoder step graph fails there and stays on the CPU, see
//! ~/claude/vtx-ocr/gpu-bench.md). Core ML (measured 2026-11-30 on an Apple M chip, each model on
//! its own) is slower than the CPU for every model and reads the recognisers wrongly, so the Mac app
//! runs on the CPU; the `coreml` feature stays for measurements.
//!
//! The `ort` linking mode is chosen with cargo features: `download-binaries` (default, development)
//! or `load-dynamic` (the app ships the official ONNX Runtime build).

use std::path::Path;
use std::sync::OnceLock;

use ort::environment::Environment;
use ort::session::builder::GraphOptimizationLevel;
use ort::session::Session;

use crate::Result;

/// Where a session runs. GPU devices keep the CPU provider behind them, as upstream does, for the
/// nodes the GPU provider does not take.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Device {
    Cpu,
    /// DirectML adapter index (0 = the default adapter).
    DirectMl(i32),
    CoreMl,
}

/// ort allows one environment per process; every session shares it.
pub fn environment() -> Result<&'static Environment> {
    static ENV: OnceLock<std::result::Result<Environment, String>> = OnceLock::new();
    ENV.get_or_init(|| ort::init().with_name("visualtex-ocr").build().map_err(|e| e.to_string()))
        .as_ref()
        .map_err(|e| crate::Error::Model(format!("ONNX Runtime could not start: {e}")))
}

/// `hardware.cpu_inference_threads()`: upstream has no psutil, so it takes the "no physical count"
/// branch, `max(1, (logical + 1) // 3)`, with `logical` = the CPUs this process may run on.
pub fn cpu_inference_threads() -> usize {
    static THREADS: OnceLock<usize> = OnceLock::new();
    *THREADS.get_or_init(|| {
        let logical = std::thread::available_parallelism().map(|n| n.get()).unwrap_or(1);
        ((logical + 1) / 3).max(1)
    })
}

/// A session for `path` on `device` with upstream's options.
pub fn session(path: &Path, device: Device) -> Result<Session> {
    let mut builder = Session::builder(environment()?)?
        .with_log_level(ort::logging::LogLevel::Fatal)?
        .with_optimization_level(GraphOptimizationLevel::All)?;
    match device {
        Device::Cpu => {
            builder = builder.with_intra_threads(cpu_inference_threads())?;
        }
        #[cfg(feature = "directml")]
        Device::DirectMl(id) => {
            use ort::ep::{DirectML, CPU};
            builder = builder
                .with_memory_pattern(false)?
                .with_parallel_execution(false)?
                .with_execution_providers([DirectML::default().with_device_id(id).build().error_on_failure(), CPU::default().build()])?;
        }
        #[cfg(feature = "coreml")]
        Device::CoreMl => {
            use ort::ep::{CoreML, CPU};
            builder = builder.with_execution_providers([CoreML::default().build().error_on_failure(), CPU::default().build()])?;
        }
        #[allow(unreachable_patterns)]
        other => {
            return Err(crate::Error::Model(format!("{other:?} is not available in this build")));
        }
    }
    Ok(builder.commit_from_file(path)?)
}

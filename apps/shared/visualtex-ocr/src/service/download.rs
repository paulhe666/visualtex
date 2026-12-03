//! Download of the model pack (feature `download`; async, for the apps' tokio runtime). The
//! behaviour follows the old Windows model downloader: the data goes to `<dest>.part`, a later call
//! resumes it with an HTTP `Range` request (a server answering 200 restarts from zero), up to 3
//! attempts with 1 s / 2 s pauses, progress snapshots at most every 500 ms (plus one at each state
//! change), immediate cancellation (the `.part` file is kept for resuming), then the SHA-256 of the
//! whole file; only a verified file is renamed to `dest`. A wrong checksum deletes the `.part`.

use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::{Duration, Instant};

use reqwest::header::{CONTENT_LENGTH, CONTENT_RANGE, RANGE};
use reqwest::{Client, StatusCode};
use serde::Serialize;
use sha2::{Digest, Sha256};
use tokio::io::{AsyncReadExt, AsyncWriteExt};
use tokio::sync::Notify;

use super::{hex, ErrorCode, ServiceError, ServiceResult};

const PROGRESS_INTERVAL: Duration = Duration::from_millis(500);
const ATTEMPTS: u32 = 3;

/// A cancel switch shared between the download task and the app (`Arc<DownloadCancel>`).
#[derive(Debug, Default)]
pub struct DownloadCancel {
    flag: AtomicBool,
    notify: Notify,
}

impl DownloadCancel {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn cancel(&self) {
        self.flag.store(true, Ordering::SeqCst);
        self.notify.notify_waiters();
    }

    pub fn is_cancelled(&self) -> bool {
        self.flag.load(Ordering::SeqCst)
    }

    /// Clears the switch for the next download.
    pub fn reset(&self) {
        self.flag.store(false, Ordering::SeqCst);
    }

    async fn cancelled(&self) {
        loop {
            let notified = self.notify.notified();
            tokio::pin!(notified);
            notified.as_mut().enable();
            if self.is_cancelled() {
                return;
            }
            notified.await;
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize)]
#[serde(rename_all = "kebab-case")]
pub enum DownloadState {
    Connecting,
    Downloading,
    /// An attempt failed; `error` says why, the next attempt follows.
    Retrying,
    Verifying,
    Complete,
}

/// A progress snapshot (serde: camelCase).
#[derive(Clone, Debug, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct DownloadProgress {
    pub state: DownloadState,
    pub downloaded_bytes: u64,
    /// 0 while unknown.
    pub total_bytes: u64,
    /// Average over the current attempt.
    pub speed_bytes_per_second: u64,
    pub eta_seconds: Option<u64>,
    /// 1-based.
    pub attempt: u32,
    pub resumed_from: u64,
    pub error: Option<String>,
}

fn part_path(dest: &Path) -> PathBuf {
    let mut name = dest.file_name().map(|n| n.to_os_string()).unwrap_or_default();
    name.push(".part");
    dest.with_file_name(name)
}

/// Downloads `url` to `dest_zip` with a default client (rustls; 30 s connect timeout, 60 s read
/// timeout). See [`download_pack_with_client`].
pub async fn download_pack(
    url: &str,
    expected_sha256: &str,
    dest_zip: &Path,
    progress: impl FnMut(&DownloadProgress),
    cancel: &DownloadCancel,
) -> ServiceResult<PathBuf> {
    let client = Client::builder()
        .user_agent(concat!("VisualTeX-OCR/", env!("CARGO_PKG_VERSION")))
        .connect_timeout(Duration::from_secs(30))
        .read_timeout(Duration::from_secs(60))
        .build()
        .map_err(|e| ServiceError::new(ErrorCode::Download, format!("cannot start the downloader: {e}")))?;
    download_pack_with_client(&client, url, expected_sha256, None, dest_zip, progress, cancel).await
}

/// Downloads `url` to `dest_zip` (see the module doc); `expected_size`, when given, is checked
/// against the server's size. Returns `dest_zip`. A cancelled download returns `OCR_CANCELLED`.
pub async fn download_pack_with_client(
    client: &Client,
    url: &str,
    expected_sha256: &str,
    expected_size: Option<u64>,
    dest_zip: &Path,
    mut progress: impl FnMut(&DownloadProgress),
    cancel: &DownloadCancel,
) -> ServiceResult<PathBuf> {
    if let Some(parent) = dest_zip.parent().filter(|p| !p.as_os_str().is_empty()) {
        tokio::fs::create_dir_all(parent).await.map_err(|e| ServiceError::io(format!("cannot create {}", parent.display()), e))?;
    }
    let part = part_path(dest_zip);
    let mut snap = DownloadProgress {
        state: DownloadState::Connecting,
        downloaded_bytes: 0,
        total_bytes: expected_size.unwrap_or(0),
        speed_bytes_per_second: 0,
        eta_seconds: None,
        attempt: 1,
        resumed_from: 0,
        error: None,
    };
    let mut attempt = 1;
    loop {
        if cancel.is_cancelled() {
            return Err(ServiceError::cancelled());
        }
        snap.attempt = attempt;
        match download_once(client, url, expected_size, &part, &mut snap, &mut progress, cancel).await {
            Ok(()) => break,
            Err(e) if e.is_cancelled() || attempt >= ATTEMPTS || !retryable(&e) => return Err(e),
            Err(e) => {
                snap.state = DownloadState::Retrying;
                snap.speed_bytes_per_second = 0;
                snap.eta_seconds = None;
                snap.error = Some(e.message.clone());
                progress(&snap);
                tokio::select! {
                    _ = cancel.cancelled() => return Err(ServiceError::cancelled()),
                    _ = tokio::time::sleep(Duration::from_secs(attempt as u64)) => {}
                }
                attempt += 1;
            }
        }
    }

    snap.state = DownloadState::Verifying;
    snap.speed_bytes_per_second = 0;
    snap.eta_seconds = Some(0);
    snap.error = None;
    progress(&snap);
    let actual = sha256_file(&part, cancel).await?;
    if !actual.eq_ignore_ascii_case(expected_sha256.trim()) {
        let _ = tokio::fs::remove_file(&part).await;
        return Err(ServiceError::new(
            ErrorCode::Checksum,
            format!("the downloaded model pack is damaged (SHA-256 {actual}, expected {}); it was deleted, please download again", expected_sha256.trim()),
        ));
    }
    if tokio::fs::metadata(dest_zip).await.is_ok() {
        tokio::fs::remove_file(dest_zip).await.map_err(|e| ServiceError::io(format!("cannot replace {}", dest_zip.display()), e))?;
    }
    tokio::fs::rename(&part, dest_zip).await.map_err(|e| ServiceError::io(format!("cannot finish {}", dest_zip.display()), e))?;
    snap.state = DownloadState::Complete;
    progress(&snap);
    Ok(dest_zip.to_path_buf())
}

/// Network trouble and server errors are retried; client errors (404, ...) and local problems are not.
fn retryable(e: &ServiceError) -> bool {
    e.code == ErrorCode::Download && (!e.message.contains("HTTP 4") || e.message.contains("HTTP 408") || e.message.contains("HTTP 429"))
}

fn net(what: &str, e: impl std::fmt::Display) -> ServiceError {
    ServiceError::new(ErrorCode::Download, format!("{what}: {e}"))
}

fn header_u64(response: &reqwest::Response, name: reqwest::header::HeaderName) -> Option<(u64, Option<u64>)> {
    let v = response.headers().get(name)?.to_str().ok()?;
    if let Some(range) = v.strip_prefix("bytes ") {
        // `bytes start-end/total`
        let (span, total) = range.split_once('/')?;
        let start = span.split_once('-')?.0.trim().parse().ok()?;
        return Some((start, total.trim().parse().ok()));
    }
    v.trim().parse().ok().map(|n| (n, None))
}

async fn download_once(
    client: &Client,
    url: &str,
    expected_size: Option<u64>,
    part: &Path,
    snap: &mut DownloadProgress,
    progress: &mut impl FnMut(&DownloadProgress),
    cancel: &DownloadCancel,
) -> ServiceResult<()> {
    let mut existing = tokio::fs::metadata(part).await.map(|m| m.len()).unwrap_or(0);
    if expected_size.is_some_and(|size| existing > size) {
        existing = 0;
    }
    if existing > 0 && expected_size == Some(existing) {
        snap.downloaded_bytes = existing;
        return Ok(());
    }
    snap.state = DownloadState::Connecting;
    snap.error = None;
    progress(snap);

    let mut request = client.get(url);
    if existing > 0 {
        request = request.header(RANGE, format!("bytes={existing}-"));
    }
    let mut response = tokio::select! {
        _ = cancel.cancelled() => return Err(ServiceError::cancelled()),
        r = request.send() => r.map_err(|e| net("cannot reach the download server", e))?,
    };
    let status = response.status();
    if existing > 0 && status == StatusCode::RANGE_NOT_SATISFIABLE {
        // The part file is complete or does not belong to this file: start again.
        let _ = tokio::fs::remove_file(part).await;
        return Err(net("download restarted", "the server rejected the resume range"));
    }
    if !status.is_success() {
        return Err(net("download failed", format!("HTTP {}", status.as_u16())));
    }
    let resume = existing > 0 && status == StatusCode::PARTIAL_CONTENT;
    let total = if resume {
        match header_u64(&response, CONTENT_RANGE) {
            Some((start, total)) if start == existing => total,
            _ => return Err(net("download failed", "the server answered the resume with the wrong range")),
        }
    } else {
        existing = 0;
        header_u64(&response, CONTENT_LENGTH).map(|(n, _)| n)
    };
    let total = total.or(expected_size);
    if let (Some(t), Some(e)) = (total, expected_size) {
        if t != e {
            return Err(ServiceError::new(ErrorCode::Download, format!("the server reports {t} bytes, expected {e}")));
        }
    }

    let mut file = tokio::fs::OpenOptions::new()
        .create(true)
        .write(true)
        .append(resume)
        .truncate(!resume)
        .open(part)
        .await
        .map_err(|e| ServiceError::io(format!("cannot write {}", part.display()), e))?;
    snap.state = DownloadState::Downloading;
    snap.resumed_from = existing;
    snap.downloaded_bytes = existing;
    snap.total_bytes = total.unwrap_or(0);
    snap.speed_bytes_per_second = 0;
    snap.eta_seconds = None;
    progress(snap);

    let started = Instant::now();
    let mut last = Instant::now();
    let mut this_attempt = 0u64;
    loop {
        let chunk = tokio::select! {
            _ = cancel.cancelled() => {
                let _ = file.flush().await;
                return Err(ServiceError::cancelled());
            }
            c = response.chunk() => c.map_err(|e| net("the download was interrupted", e))?,
        };
        let Some(chunk) = chunk else { break };
        file.write_all(&chunk).await.map_err(|e| ServiceError::io(format!("cannot write {}", part.display()), e))?;
        this_attempt += chunk.len() as u64;
        snap.downloaded_bytes = existing + this_attempt;
        if last.elapsed() >= PROGRESS_INTERVAL {
            let speed = (this_attempt as f64 / started.elapsed().as_secs_f64().max(0.001)) as u64;
            snap.speed_bytes_per_second = speed;
            snap.eta_seconds = total.filter(|_| speed > 0).map(|t| t.saturating_sub(snap.downloaded_bytes) / speed);
            progress(snap);
            last = Instant::now();
        }
    }
    file.flush().await.map_err(|e| ServiceError::io(part.display(), e))?;
    file.sync_all().await.map_err(|e| ServiceError::io(part.display(), e))?;
    drop(file);
    let size = tokio::fs::metadata(part).await.map_err(|e| ServiceError::io(part.display(), e))?.len();
    if let Some(t) = total {
        if size != t {
            return Err(net("the download is incomplete", format!("{size} of {t} bytes")));
        }
    }
    snap.downloaded_bytes = size;
    snap.total_bytes = size;
    Ok(())
}

async fn sha256_file(path: &Path, cancel: &DownloadCancel) -> ServiceResult<String> {
    let mut file = tokio::fs::File::open(path).await.map_err(|e| ServiceError::io(path.display(), e))?;
    let mut hasher = Sha256::new();
    let mut buf = vec![0u8; 1 << 20];
    loop {
        if cancel.is_cancelled() {
            return Err(ServiceError::cancelled());
        }
        let n = file.read(&mut buf).await.map_err(|e| ServiceError::io(path.display(), e))?;
        if n == 0 {
            break;
        }
        hasher.update(&buf[..n]);
    }
    Ok(hex(&hasher.finalize()))
}

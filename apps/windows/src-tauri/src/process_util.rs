//! Small process and disk helpers: the absolute Windows PowerShell path, decoding a child process's output (UTF-8 or
//! the system code pages) and the free space of a folder.

use std::path::{Path, PathBuf};

#[cfg(windows)]
const MB_ERR_INVALID_CHARS: u32 = 0x0000_0008;

#[cfg(windows)]
#[link(name = "kernel32")]
unsafe extern "system" {
    fn GetACP() -> u32;
    fn GetOEMCP() -> u32;
    fn MultiByteToWideChar(
        code_page: u32,
        flags: u32,
        multi_byte: *const i8,
        byte_count: i32,
        wide_char: *mut u16,
        wide_count: i32,
    ) -> i32;
    fn GetDiskFreeSpaceExW(
        directory_name: *const u16,
        free_bytes_available: *mut u64,
        total_number_of_bytes: *mut u64,
        total_number_of_free_bytes: *mut u64,
    ) -> i32;
}

/// Windows PowerShell 5.1 under SystemRoot (never a PATH lookup).
pub fn windows_powershell_executable() -> Result<PathBuf, String> {
    let mut roots = Vec::new();
    for name in ["SystemRoot", "WINDIR"] {
        if let Some(value) = std::env::var_os(name) {
            let root = PathBuf::from(value);
            if !roots.iter().any(|existing| existing == &root) {
                roots.push(root);
            }
        }
    }
    let conventional = PathBuf::from(r"C:\Windows");
    if !roots.iter().any(|existing| existing == &conventional) {
        roots.push(conventional);
    }
    for root in roots {
        for system_directory in ["Sysnative", "System32"] {
            let candidate = root
                .join(system_directory)
                .join("WindowsPowerShell")
                .join("v1.0")
                .join("powershell.exe");
            if candidate.is_file() {
                return Ok(candidate);
            }
        }
    }
    Err("Windows PowerShell was not found under SystemRoot\\System32\\WindowsPowerShell\\v1.0; VisualTeX does not use PATH lookup for it".to_string())
}

/// A child process's output as text: UTF-8, else the OEM/ANSI code page (or GBK), else lossy UTF-8.
pub(crate) fn decode_process_output(bytes: &[u8]) -> String {
    if let Ok(text) = std::str::from_utf8(bytes) {
        return text.to_string();
    }

    #[cfg(windows)]
    {
        let system_code_pages = unsafe { [GetOEMCP(), GetACP(), 936] };
        let mut attempted = Vec::new();
        for code_page in system_code_pages {
            if code_page == 65001 || attempted.contains(&code_page) {
                continue;
            }
            attempted.push(code_page);
            if let Some(text) = decode_windows_code_page(bytes, code_page) {
                return text;
            }
        }
    }

    String::from_utf8_lossy(bytes).to_string()
}

#[cfg(windows)]
fn decode_windows_code_page(bytes: &[u8], code_page: u32) -> Option<String> {
    if bytes.is_empty() {
        return Some(String::new());
    }
    let byte_count = i32::try_from(bytes.len()).ok()?;
    let required = unsafe {
        MultiByteToWideChar(
            code_page,
            MB_ERR_INVALID_CHARS,
            bytes.as_ptr().cast(),
            byte_count,
            std::ptr::null_mut(),
            0,
        )
    };
    if required <= 0 {
        return None;
    }
    let mut wide = vec![0_u16; required as usize];
    let written = unsafe {
        MultiByteToWideChar(
            code_page,
            MB_ERR_INVALID_CHARS,
            bytes.as_ptr().cast(),
            byte_count,
            wide.as_mut_ptr(),
            required,
        )
    };
    if written <= 0 {
        return None;
    }
    Some(String::from_utf16_lossy(&wide[..written as usize]))
}

fn nearest_existing_ancestor(path: &Path) -> Option<PathBuf> {
    let mut current = path.to_path_buf();
    loop {
        if current.exists() {
            return Some(current);
        }
        if !current.pop() {
            return None;
        }
    }
}

/// Free bytes for the user on the volume of `path` (or its nearest existing parent).
#[cfg(windows)]
pub fn available_space_bytes(path: &Path) -> Option<u64> {
    use std::os::windows::ffi::OsStrExt;

    let existing = nearest_existing_ancestor(path)?;
    let wide = existing
        .as_os_str()
        .encode_wide()
        .chain(std::iter::once(0))
        .collect::<Vec<_>>();
    let mut available = 0_u64;
    let mut total = 0_u64;
    let mut free = 0_u64;
    let success =
        unsafe { GetDiskFreeSpaceExW(wide.as_ptr(), &mut available, &mut total, &mut free) };
    (success != 0).then_some(available)
}

#[cfg(not(windows))]
pub fn available_space_bytes(path: &Path) -> Option<u64> {
    let _ = nearest_existing_ancestor(path);
    None
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn utf8_output_is_kept() {
        assert_eq!(decode_process_output("正在安装".as_bytes()), "正在安装");
    }

    #[cfg(windows)]
    #[test]
    fn windows_gbk_output_is_converted_to_utf8() {
        let gbk = b"\xd0\xc5\xcf\xa2: \xd3\xc3\xcc\xe1\xb9\xa9\xb5\xc4\xc4\xa3\xca\xbd\xce\xde\xb7\xa8\xd5\xd2\xb5\xbd\xce\xc4\xbc\xfe\xa1\xa3";
        assert_eq!(decode_process_output(gbk), "信息: 用提供的模式无法找到文件。");
    }
}

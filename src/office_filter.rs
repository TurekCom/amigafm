//! Optional Word 97 filter. Work from private copies, never the active office profile.
use super::{CREATE_NO_WINDOW_FLAG, worker_process};
use std::io::{self, Read};
use std::os::windows::{io::AsRawHandle, process::CommandExt};
use std::path::PathBuf;
use std::process::{Command, Stdio};
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::{Duration, Instant};
use std::{env, fs, thread};
use windows_sys::Win32::System::JobObjects::AssignProcessToJobObject;

pub(super) fn program() -> Option<PathBuf> {
    #[cfg(test)]
    if let Some(dir) = env::var_os("AMIGA_TEST_LIBREOFFICE") {
        let path = PathBuf::from(dir).join("program/soffice.com");
        if path.is_absolute() && path.is_file() && path.with_file_name("soffice.bin").is_file() {
            return Some(path);
        }
    }
    let portable = env::current_exe()
        .ok()
        .and_then(|p| p.parent().map(|d| d.join("tools/LibreOffice")));
    portable
        .into_iter()
        .chain(
            ["ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"]
                .into_iter()
                .filter_map(env::var_os)
                .map(PathBuf::from)
                .filter(|p| p.is_absolute())
                .map(|p| p.join("LibreOffice")),
        )
        .map(|p| p.join("program/soffice.com"))
        .find(|p| p.is_file() && p.with_file_name("soffice.bin").is_file())
}

const COMPOUND_FILE: [u8; 8] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const LIMIT: u64 = 48 * 1024 * 1024;
pub(super) fn convert(bytes: &[u8], to_doc: bool, canceled: &AtomicBool) -> io::Result<Vec<u8>> {
    if canceled.load(Ordering::Acquire) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    if !to_doc && !bytes.starts_with(&COMPOUND_FILE) {
        return Err(io::Error::other(
            "Plik nie jest dokumentem Word w formacie DOC.",
        ));
    }
    let exe =
        program().ok_or_else(|| io::Error::other("Filtr Word 97 wymaga pakietu LibreOffice."))?;
    let dir = tempfile::tempdir()?;
    let profile = dir.path().join("profil");
    let user = profile.join("user");
    fs::create_dir_all(&user)?;
    let url = url::Url::from_directory_path(&profile)
        .map_err(|_| io::Error::other("Nie można przygotować profilu konwersji."))?;
    fs::write(
        user.join("registrymodifications.xcu"),
        r#"<?xml version="1.0" encoding="UTF-8"?>
        <oor:items xmlns:oor="http://openoffice.org/2001/registry">
        <item oor:path="/org.openoffice.Office.Common/Security/Scripting"><prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop></item>
        <item oor:path="/org.openoffice.Office.Writer/Content/Update"><prop oor:name="Link" oor:op="fuse"><value>2</value></prop></item>
        </oor:items>"#,
    )?;
    let (src, filter, dest) = if to_doc {
        ("plik.docx", "doc:MS Word 97", "plik.doc")
    } else {
        ("plik.doc", "docx:Office Open XML Text", "plik.docx")
    };
    let copy = dir.path().join(src);
    fs::write(&copy, bytes)?;
    let job = worker_process::limit_job(1024 * 1024 * 1024)?;
    let mut child = Command::new(exe)
        .arg(format!("-env:UserInstallation={url}"))
        .args([
            "--headless",
            "--nologo",
            "--nodefault",
            "--norestore",
            "--nofirststartwizard",
            "--convert-to",
            filter,
            "--outdir",
        ])
        .arg(dir.path())
        .arg(copy)
        .current_dir(dir.path())
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .creation_flags(CREATE_NO_WINDOW_FLAG)
        .spawn()?;
    if unsafe { AssignProcessToJobObject(job.as_raw_handle(), child.as_raw_handle()) } == 0 {
        let err = io::Error::last_os_error();
        let _ = child.kill();
        let _ = child.wait();
        return Err(err);
    }
    let start = Instant::now();
    let result = loop {
        if canceled.load(Ordering::Acquire) {
            break Err(io::ErrorKind::Interrupted.into());
        }
        if start.elapsed() >= Duration::from_secs(120) {
            break Err(io::Error::new(
                io::ErrorKind::TimedOut,
                "Konwersja dokumentu Word trwała zbyt długo.",
            ));
        }
        match child.try_wait() {
            Ok(Some(s)) if s.success() => break Ok(()),
            Ok(Some(_)) => {
                break Err(io::Error::other(
                    "Nie udało się przekonwertować dokumentu Word.",
                ));
            }
            Ok(None) => thread::sleep(Duration::from_millis(50)),
            Err(e) => break Err(e),
        }
    };
    drop(job);
    let _ = child.wait();
    result?;
    let mut data = Vec::new();
    fs::File::open(dir.path().join(dest))
        .map_err(|_| io::Error::other("LibreOffice nie utworzył dokumentu Word."))?
        .take(LIMIT + 1)
        .read_to_end(&mut data)?;
    if data.len() as u64 > LIMIT {
        return Err(io::Error::other(
            "Dokument przekracza rozmiar obsługiwany przez konwersję.",
        ));
    }
    if to_doc
        && (!data.starts_with(&COMPOUND_FILE)
            || !data
                .windows(24)
                .any(|s| s == b"W\0o\0r\0d\0D\0o\0c\0u\0m\0e\0n\0t\0"))
    {
        return Err(io::Error::other(
            "Nie powstał prawidłowy dokument Word 97–2003.",
        ));
    }
    Ok(data)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn refuses_renamed_and_canceled_input_before_starting_office() {
        let canceled = AtomicBool::new(false);
        assert!(convert(b"not a DOC", false, &canceled).is_err());
        canceled.store(true, Ordering::Release);
        assert_eq!(
            convert(&COMPOUND_FILE, false, &canceled)
                .unwrap_err()
                .kind(),
            io::ErrorKind::Interrupted
        );
    }
}

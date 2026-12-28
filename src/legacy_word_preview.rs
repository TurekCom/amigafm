use std::io::{self, Write};
use std::os::windows::{io::AsRawHandle, process::CommandExt};
use std::path::PathBuf;
use std::process::{Command, Stdio};
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::{Duration, Instant};
use std::{env, fs, thread};
use windows_sys::Win32::System::JobObjects::AssignProcessToJobObject;

use super::{CREATE_NO_WINDOW_FLAG, document_preview::{self, Document}, worker_process};

pub(super) const ENGINE_REQUIRED: &str =
    "Podgląd DOC wymaga konwertera z klasycznej instalacji programu Microsoft Word.";
const COMPOUND_FILE: [u8; 8] = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const OUTPUT_LIMIT: u64 = 48 * 1024 * 1024;
const TIMEOUT: Duration = Duration::from_secs(30);

pub(super) struct Engine(PathBuf);

impl Engine {
    pub(super) fn discover() -> Option<Self> {
        ["ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"].into_iter()
            .filter_map(env::var_os)
            .map(PathBuf::from)
            .filter(|root| root.is_absolute())
            .flat_map(|root| ["Microsoft Office/root/Office16", "Microsoft Office/Office16"].map(|path| root.join(path)))
            .map(|path| path.join("Wordconv.exe"))
            .find(|path| path.is_file())
            .map(Self)
    }

    pub(super) fn preview(&self, bytes: &[u8], title: &str, canceled: &AtomicBool) -> io::Result<Document> {
        if canceled.load(Ordering::Acquire) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        if !bytes.starts_with(&COMPOUND_FILE) {
            return Err(io::Error::other("Plik nie jest dokumentem Word w formacie DOC."));
        }
        let input = document_preview::preview_working_file("dokument.doc", |file| file.write_all(bytes))?;
        let output = document_preview::preview_working_file("podglad.docx", |_| Ok(()))?;
        if canceled.load(Ordering::Acquire) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        let mut command = Command::new(&self.0);
        command.args(["-oice", "-nme"]).arg(&input.path).arg(&output.path)
            .current_dir(input.path.parent().unwrap())
            .stdin(Stdio::null()).stdout(Stdio::null()).stderr(Stdio::null())
            .creation_flags(CREATE_NO_WINDOW_FLAG);
        let job = worker_process::limit_job(512 * 1024 * 1024)?;
        let mut child = command.spawn()
            .map_err(|error| io::Error::other(format!("Nie można uruchomić konwertera Worda. {error}")))?;
        if unsafe { AssignProcessToJobObject(job.as_raw_handle(), child.as_raw_handle()) } == 0 {
            let error = io::Error::last_os_error();
            let _ = child.kill();
            let _ = child.wait();
            return Err(error);
        }
        let start = Instant::now();
        let status = loop {
            if canceled.load(Ordering::Acquire) {
                break Err(io::ErrorKind::Interrupted.into());
            }
            if start.elapsed() >= TIMEOUT {
                break Err(io::Error::new(io::ErrorKind::TimedOut, "Wczytywanie dokumentu DOC trwało zbyt długo."));
            }
            match child.try_wait() {
                Ok(Some(status)) => break Ok(status),
                Ok(None) => thread::sleep(Duration::from_millis(25)),
                Err(error) => break Err(error),
            }
        };
        drop(job);
        let _ = child.wait();
        let success = status?.success();
        let file = fs::File::open(&output.path)?;
        let size = file.metadata()?.len();
        if !success || size == 0 {
            return Err(io::Error::other("Konwerter Worda nie odczytał tego pliku DOC."));
        }
        if size > OUTPUT_LIMIT {
            return Err(io::Error::other("Plik przekracza limit podglądu dokumentu."));
        }
        document_preview::from_docx(file, title, canceled)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn invalid_or_canceled_preview_does_not_invoke_word() {
        let engine = Engine(PathBuf::from("amiga-fm-nonexistent-word-converter.exe"));
        let error = engine.preview(b"Zmieniono tylko rozszerzenie.", "Plik", &AtomicBool::new(false)).err().unwrap();
        assert_eq!(error.to_string(), "Plik nie jest dokumentem Word w formacie DOC.");
        let error = engine.preview(&COMPOUND_FILE, "Plik", &AtomicBool::new(true)).err().unwrap();
        assert_eq!(error.kind(), io::ErrorKind::Interrupted);
    }
}

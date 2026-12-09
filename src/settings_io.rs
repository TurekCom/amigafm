use std::fs::{self, OpenOptions};
use std::io::{self, Write};
use std::path::Path;
use std::sync::atomic::{AtomicU64, Ordering};

static NEXT_FILE: AtomicU64 = AtomicU64::new(0);

pub(super) fn write_settings(path: &Path, contents: &[u8]) -> io::Result<()> {
    let parent = path
        .parent()
        .ok_or_else(|| io::Error::other("Brak katalogu ustawień"))?;
    let (temporary, mut file) = loop {
        let sequence = NEXT_FILE.fetch_add(1, Ordering::Relaxed);
        let candidate = parent.join(format!(
            ".amigafm-settings-{}-{sequence}.tmp",
            std::process::id()
        ));
        match OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&candidate)
        {
            Ok(file) => break (candidate, file),
            Err(error) if error.kind() == io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(error),
        }
    };

    let written = file.write_all(contents).and_then(|_| file.sync_all());
    drop(file);
    let replaced = written.and_then(|_| fs::rename(&temporary, path));
    if replaced.is_err() {
        let _ = fs::remove_file(temporary);
    }
    replaced
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn replacement_and_failed_rename_leave_no_partial_settings_file() {
        let sequence = NEXT_FILE.fetch_add(1, Ordering::Relaxed);
        let dir = std::env::temp_dir().join(format!(
            "amigafm-settings-test-{}-{sequence}",
            std::process::id()
        ));
        fs::create_dir(&dir).unwrap();
        let settings = dir.join("settings.json");
        let blocked = dir.join("blocked");
        fs::create_dir(&blocked).unwrap();
        write_settings(&settings, b"old").unwrap();
        write_settings(&settings, b"updated").unwrap();
        assert!(write_settings(&blocked, b"interrupted").is_err());
        assert_eq!(fs::read(&settings).unwrap(), b"updated");
        assert_eq!(fs::read_dir(&dir).unwrap().count(), 2);
        fs::remove_file(settings).unwrap();
        fs::remove_dir(blocked).unwrap();
        fs::remove_dir(dir).unwrap();
    }
}

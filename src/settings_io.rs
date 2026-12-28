use std::fs::{self, OpenOptions};
use std::io::{self, Read, Write};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::thread;
use std::time::{Duration, Instant};

static NEXT_FILE: AtomicU64 = AtomicU64::new(0);
const MAX_PROFILE_SIZE: u64 = 8 * 1024 * 1024;
const LOCK_WAIT: Duration = Duration::from_secs(5);

pub(super) fn recovery_path(profile: &Path) -> PathBuf {
    profile.with_file_name("settings.last-good.json")
}

pub(super) fn restore_path(profile: &Path) -> PathBuf {
    profile.with_file_name("settings.restore.json")
}

pub(super) fn read_profile(path: &Path) -> io::Result<serde_json::Value> {
    let mut bytes = Vec::new();
    fs::File::open(path)?.take(MAX_PROFILE_SIZE + 1).read_to_end(&mut bytes)?;
    if bytes.len() as u64 > MAX_PROFILE_SIZE {
        return Err(io::Error::other("Plik ustawień jest zbyt duży"));
    }
    let bytes = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(&bytes);
    let document: serde_json::Value = serde_json::from_slice(bytes)
        .map_err(|_| io::Error::other("Nieprawidłowy plik ustawień Amiga FM"))?;
    if !document.as_object().is_some_and(|fields| {
        ["view_options", "favorite_directories", "left_panel_location", "keyboard_shortcuts_version"]
            .iter().any(|key| fields.contains_key(*key))
    }) {
        return Err(io::Error::other("Wybierz kopię konfiguracji Amiga FM"));
    }
    Ok(document)
}

pub(super) fn restore_legacy_fields(
    current: &mut serde_json::Value,
    backup: &serde_json::Value,
) -> bool {
    let (Some(current), Some(backup)) = (current.as_object_mut(), backup.as_object()) else { return false; };
    if current.contains_key("keyboard_shortcuts_version") || !backup.contains_key("keyboard_shortcuts_version") {
        return false;
    }
    let original = current.clone();
    for (key, value) in backup {
        current.entry(key.clone()).or_insert_with(|| value.clone());
    }
    if let Some(view) = current.get_mut("view_options").and_then(serde_json::Value::as_object_mut)
        && let Some(previous) = backup.get("view_options").and_then(serde_json::Value::as_object)
    {
        for (key, value) in previous {
            view.entry(key.clone()).or_insert_with(|| value.clone());
        }
    }
    // An older version can remove an ordinary favorite. Keep its change when recovering shortcuts.
    if !original.contains_key("favorite_options") {
        let paths = ["favorite_directories", "favorite_files"].into_iter()
            .flat_map(|key| current.get(key).and_then(serde_json::Value::as_array).into_iter().flatten())
            .cloned().collect::<Vec<_>>();
        if let Some(options) = current.get_mut("favorite_options").and_then(serde_json::Value::as_object_mut) {
            for slot in options.iter_mut()
                .filter(|(key, _)| matches!(key.as_str(), "shortcuts" | "extra_shortcuts"))
                .filter_map(|(_, value)| value.as_array_mut()).flatten()
            {
                if let Some(path) = slot.get("path")
                    && slot.get("profile_id").is_none()
                    && !paths.contains(path)
                {
                    *slot = serde_json::Value::Null;
                }
            }
        }
    }
    *current != original
}

pub(super) fn apply_staged_restore(profile: &Path) -> io::Result<()> {
    let staged = restore_path(profile);
    match fs::read(profile) {
        Ok(current) => write_settings(&profile.with_file_name("settings.before-restore.json"), &current)?,
        Err(error) if error.kind() == io::ErrorKind::NotFound => {}
        Err(error) => return Err(error),
    }
    fs::rename(staged, profile)
}

/// Held while one window reads and replaces the profile. The file stays, also for the administrator window.
pub(super) fn lock_profile(profile: &Path) -> io::Result<fs::File> {
    let lock = OpenOptions::new().read(true).write(true).create(true).truncate(false)
        .open(profile.with_file_name("settings.lock"))?;
    let started = Instant::now();
    loop {
        match lock.try_lock() {
            Err(fs::TryLockError::WouldBlock) if started.elapsed() < LOCK_WAIT => thread::sleep(Duration::from_millis(20)),
            Err(fs::TryLockError::WouldBlock) => return Err(io::Error::other(
                "Drugie okno Amiga FM właśnie zapisuje ustawienia. Spróbuj ponownie.",
            )),
            // A redirected profile folder may not support locks. Saving still matters more.
            Ok(()) | Err(fs::TryLockError::Error(_)) => return Ok(lock),
        }
    }
}

/// Compare with the file itself: it can be damaged even when the settings are the same.
pub(super) fn write_changed_settings(path: &Path, contents: &[u8]) -> io::Result<()> {
    if fs::read(path).is_ok_and(|saved| saved == contents) {
        return Ok(());
    }
    write_settings(path, contents)
}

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
    fn a_lock_of_another_process_is_waited_for_and_ends_with_it() {
        use std::os::windows::process::CommandExt;
        use std::process::{Command, Stdio};
        const PROFILE: &str = "AMIGAFM_TEST_LOCKED_PROFILE";
        // The second process runs this test too and only holds the lock.
        if let Some(profile) = std::env::var_os(PROFILE) {
            let _lock = lock_profile(Path::new(&profile)).unwrap();
            fs::write(Path::new(&profile).with_extension("ready"), "").unwrap();
            let _ = io::stdin().read(&mut [0]);
            return;
        }
        let directory = tempfile::tempdir().unwrap();
        let profile = directory.path().join("settings.json");
        let mut other = Command::new(std::env::current_exe().unwrap())
            .args(["--exact", "settings_io::tests::a_lock_of_another_process_is_waited_for_and_ends_with_it"])
            .env(PROFILE, &profile).creation_flags(super::super::CREATE_NO_WINDOW_FLAG).stdin(Stdio::piped()).stdout(Stdio::null()).stderr(Stdio::null())
            .spawn().unwrap();
        let started = Instant::now();
        while !profile.with_extension("ready").exists() {
            assert!(started.elapsed() < Duration::from_secs(20) && other.try_wait().unwrap().is_none());
            thread::sleep(Duration::from_millis(10));
        }
        let started = Instant::now();
        assert!(lock_profile(&profile).unwrap_err().to_string().starts_with("Drugie okno"));
        assert!((LOCK_WAIT..LOCK_WAIT * 2).contains(&started.elapsed()));

        // A process that ends without unlocking does not block the next save.
        let waiting = thread::spawn(move || lock_profile(&profile).is_ok());
        thread::sleep(Duration::from_millis(200));
        assert!(!waiting.is_finished());
        other.kill().unwrap();
        other.wait().unwrap();
        assert!(waiting.join().unwrap());
    }

    #[test]
    fn legacy_write_restores_missing_shortcuts_and_preserves_explicit_choices() {
        use serde_json::json;
        let backup = json!({
            "keyboard_shortcuts_version": 2, "keyboard_shortcuts": {"16": [{"key": 119}]},
            "favorite_directories": ["C:/zachowany", "C:/usuniety"],
            "favorite_options": {"shortcuts": [{"path": "C:/zachowany"}, {"path": "C:/usuniety"}]},
            "view_options": {"show_size": false, "announce_extra_actions": false}
        });
        let mut current = json!({"favorite_directories": ["C:/zachowany"], "view_options": {"show_size": true}});
        assert!(restore_legacy_fields(&mut current, &backup));
        assert_eq!(current["keyboard_shortcuts"]["16"][0]["key"], 119);
        assert_eq!(current["favorite_options"]["shortcuts"][0]["path"], "C:/zachowany");
        assert!(current["favorite_options"]["shortcuts"][1].is_null());
        assert_eq!(current["view_options"], json!({"show_size": true, "announce_extra_actions": false}));

        let mut cleared = json!({"keyboard_shortcuts_version": 2, "favorite_options": {"shortcuts": []}});
        assert!(!restore_legacy_fields(&mut cleared, &backup));
        assert_eq!(cleared["favorite_options"]["shortcuts"], json!([]));
    }

    #[test]
    fn staged_restore_keeps_the_previous_profile_and_rejects_unrelated_json() {
        let sequence = NEXT_FILE.fetch_add(1, Ordering::Relaxed);
        let directory = std::env::temp_dir().join(format!("amigafm-restore-{}-{sequence}", std::process::id()));
        fs::create_dir(&directory).unwrap();
        let profile = directory.join("settings.json");
        let staged = restore_path(&profile);
        let previous = directory.join("settings.before-restore.json");
        write_settings(&profile, br#"{"favorite_directories":["C:/Przed"]}"#).unwrap();
        write_settings(&staged, br#"{"unrelated":1}"#).unwrap();
        assert!(read_profile(&staged).is_err());
        write_settings(&staged, b"\xef\xbb\xbf{\"favorite_directories\":[]}").unwrap();
        assert!(read_profile(&staged).is_ok());
        apply_staged_restore(&profile).unwrap();
        assert_eq!(read_profile(&profile).unwrap()["favorite_directories"], serde_json::json!([]));
        assert_eq!(read_profile(&previous).unwrap()["favorite_directories"][0], "C:/Przed");
        assert!(!staged.exists());
        fs::remove_file(previous).unwrap();
        fs::remove_file(profile).unwrap();
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn unchanged_settings_are_not_written_again_but_a_damaged_file_is_replaced() {
        let directory = tempfile::tempdir().unwrap();
        let settings = directory.path().join("settings.json");
        let old = std::time::SystemTime::now() - std::time::Duration::from_secs(3600);
        write_changed_settings(&settings, b"saved").unwrap();
        fs::File::options().write(true).open(&settings).unwrap().set_modified(old).unwrap();
        let before = fs::metadata(&settings).unwrap().modified().unwrap();
        write_changed_settings(&settings, b"saved").unwrap();
        assert_eq!(fs::metadata(&settings).unwrap().modified().unwrap(), before);
        for damaged in [&b"sav"[..], b"\0\0\0\0\0", b""] {
            fs::write(&settings, damaged).unwrap();
            write_changed_settings(&settings, b"saved").unwrap();
            assert_eq!(fs::read(&settings).unwrap(), b"saved");
        }
    }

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

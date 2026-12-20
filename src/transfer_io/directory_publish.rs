//! Finish a complete directory copy atomically. Cloud providers may hold a
//! child without FILE_SHARE_DELETE or convert a folder into a placeholder.
use super::{LocalPathState, cloud_move, path_exists, rename_new};
use std::io::{self, Write};
use std::path::Path;
use std::time::{Duration, SystemTime};
use windows_sys::Win32::Foundation::ERROR_ACCESS_DENIED;
use windows_sys::Win32::Storage::FileSystem::FILE_ATTRIBUTE_REPARSE_POINT;

fn directory(path: &Path) -> io::Result<LocalPathState> {
    let file = LocalPathState::open_metadata(path)?;
    let state = LocalPathState::read_handle(&file)?;
    if !state.is_directory()
        || (state.kind & FILE_ATTRIBUTE_REPARSE_POINT != 0 && !cloud_move::cloud_handle(&file)?)
    {
        return Err(io::Error::other(
            "Folder kopii został zastąpiony lub jest łączem.",
        ));
    }
    Ok(state)
}

// Only the Cloud Files marker may change. The opened object must have been
// identified as a directory, and any reparse tag was checked above.
pub(super) fn still_same(before: &LocalPathState, now: &LocalPathState) -> bool {
    before.file_index != [0, 0]
        && before.file_index == now.file_index
        && before.same_volume(now)
        && before.creation_time == now.creation_time
        && before.is_directory()
        && now.is_directory()
}

fn diagnostic(phase: &str, attempt: usize, code: i32) {
    if cfg!(test) {
        return;
    }
    // No names, paths, or URLs. A logging failure must never affect a copy.
    let Some(appdata) = std::env::var_os("LOCALAPPDATA") else {
        return;
    };
    let path = Path::new(&appdata)
        .join("AmigaFmNative")
        .join("transfer.log");
    if std::fs::symlink_metadata(&path).is_ok_and(|s| !s.is_file() || s.len() > 512 * 1024) {
        return;
    }
    if let Ok(mut f) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(path)
    {
        let utc = SystemTime::now()
            .duration_since(SystemTime::UNIX_EPOCH)
            .unwrap_or_default()
            .as_secs();
        let _ = writeln!(f, "{utc} {phase} attempt={attempt} win32={code}");
    }
}

pub(super) fn publish(
    source: &Path,
    destination: &Path,
    canceled: impl Fn() -> bool,
) -> io::Result<()> {
    if canceled() {
        return Err(io::ErrorKind::Interrupted.into());
    }
    if !std::fs::symlink_metadata(source)?.is_dir() {
        return rename_new(source, destination);
    }
    let stage = source
        .parent()
        .ok_or_else(|| io::Error::other("Brak folderu kopii."))?;
    let parent = destination
        .parent()
        .ok_or_else(|| io::Error::other("Brak folderu docelowego."))?;
    let original = directory(source)?;
    let original_stage = directory(stage)?;
    let original_parent = directory(parent)?;
    let mut delay = 1;
    for attempt in 1..=13 {
        if canceled() {
            return Err(io::ErrorKind::Interrupted.into());
        }
        if attempt > 1 {
            if path_exists(destination)? {
                return Err(io::ErrorKind::AlreadyExists.into());
            }
            if !still_same(&original_stage, &directory(stage)?)
                || !still_same(&original_parent, &directory(parent)?)
                || !still_same(&original, &directory(source)?)
            {
                return Err(io::Error::other(
                    "Folder zmienił się podczas oczekiwania na dostęp. Nie nadpisano danych.",
                ));
            }
        }
        // No replace flag. A concurrent new folder always wins.
        match rename_new(source, destination) {
            Ok(()) => {
                if attempt > 1 {
                    diagnostic("directory-renamed", attempt, 0);
                }
                return Ok(());
            }
            Err(err) => {
                let code = err.raw_os_error().unwrap_or_default();
                if path_exists(destination).unwrap_or(false) {
                    return Err(io::ErrorKind::AlreadyExists.into());
                }
                let transient = cloud_move::is_busy(&err) || code == ERROR_ACCESS_DENIED as i32;
                if !transient || attempt == 13 {
                    diagnostic("directory-rename-failed", attempt, code);
                    return Err(err);
                }
                if attempt == 1 {
                    diagnostic("directory-rename-wait", attempt, code);
                }
                for _ in 0..delay {
                    if canceled() {
                        return Err(io::ErrorKind::Interrupted.into());
                    }
                    std::thread::sleep(Duration::from_millis(40));
                }
                delay = (delay * 2).min(16);
            }
        }
    }
    unreachable!()
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::{
        fs,
        os::windows::fs::OpenOptionsExt,
        sync::atomic::{AtomicUsize, Ordering},
    };
    use windows_sys::Win32::Storage::FileSystem::FILE_SHARE_READ;

    #[test]
    fn child_locked_by_sync_then_released() {
        let root = tempfile::tempdir().unwrap();
        let from = root
            .path()
            .join(".amigafm-transfer-test.tmp")
            .join("payload");
        fs::create_dir_all(&from).unwrap();
        let to = root.path().join("Czapski 2026");
        for i in 1..=7 {
            fs::write(from.join(format!("{i}.mp3")), [i; 8]).unwrap();
        }
        let lock = fs::OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ)
            .open(from.join("7.mp3"))
            .unwrap();
        let err = rename_new(&from, &to).unwrap_err();
        assert!(
            cloud_move::is_busy(&err) || err.raw_os_error() == Some(5),
            "{err:?}"
        );
        let release = std::thread::spawn(move || {
            std::thread::sleep(Duration::from_millis(350));
            drop(lock);
        });
        publish(&from, &to, || false).unwrap();
        release.join().unwrap();
        assert!(!from.exists());
        for i in 1..=7 {
            assert_eq!(fs::read(to.join(format!("{i}.mp3"))).unwrap(), [i; 8]);
        }
    }

    #[test]
    fn blocked_folder_can_be_canceled_or_lose_the_name() {
        let root = tempfile::tempdir().unwrap();
        let from = root.path().join("payload");
        let to = root.path().join("Docelowy");
        fs::create_dir(&from).unwrap();
        let child = from.join("busy.mp3");
        fs::write(&child, b"audio").unwrap();
        let _lock = fs::OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ)
            .open(&child)
            .unwrap();
        let polls = AtomicUsize::new(0);
        let err = publish(&from, &to, || polls.fetch_add(1, Ordering::SeqCst) >= 3).unwrap_err();
        assert_eq!(err.kind(), io::ErrorKind::Interrupted);
        let polls = AtomicUsize::new(0);
        let err = publish(&from, &to, || {
            if polls.fetch_add(1, Ordering::SeqCst) == 2 {
                fs::create_dir(&to).unwrap();
                fs::write(to.join("inne"), b"keep").unwrap();
            }
            false
        })
        .unwrap_err();
        assert_eq!(err.kind(), io::ErrorKind::AlreadyExists);
        assert_eq!(fs::read(to.join("inne")).unwrap(), b"keep");
        assert!(from.exists());
    }
}

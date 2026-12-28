//! Delayed cleanup is restricted to the same, still empty transfer directory.
//! Never replay a recursive removal after control has returned to the user.
use super::{LocalPathState, LocalStage};
use std::fs;
use std::io;
use std::mem::size_of;
use std::os::windows::{fs::OpenOptionsExt, io::AsRawHandle};
use std::path::PathBuf;
use std::sync::{OnceLock, mpsc};
use std::thread;
use std::time::Duration;
use windows_sys::Win32::Foundation::{ERROR_LOCK_VIOLATION, ERROR_SHARING_VIOLATION};
use windows_sys::Win32::Storage::FileSystem::{
    DELETE, FILE_DISPOSITION_INFO, FILE_FLAG_BACKUP_SEMANTICS, FILE_FLAG_OPEN_REPARSE_POINT,
    FILE_READ_ATTRIBUTES, FILE_SHARE_READ, FILE_SHARE_WRITE, FileDispositionInfo,
    SetFileInformationByHandle,
};

const LIMIT: usize = 256;
const ATTEMPTS: u8 = 20;

struct Retry {
    path: PathBuf,
    expected: LocalPathState,
    remaining: u8,
}

impl LocalStage {
    pub(super) fn clean_up(&self, empty_only: bool) {
        let remove = || {
            if empty_only {
                fs::remove_dir(&self.directory)
            } else {
                fs::remove_dir_all(&self.directory)
            }
        };
        let Some(expected) = &self.identity else {
            // No reliable file ID on this volume. Keep the original one-shot cleanup.
            let _ = remove();
            return;
        };
        match LocalPathState::read(&self.directory) {
            Ok(actual) if !expected.same_object(&actual) => {
                // A sync provider can add a Cloud Files tag between mkdir and
                // publication. Never recurse here: ask Windows to remove only
                // the same empty directory under an identity-checked handle.
                if !super::directory_publish::still_same(expected, &actual) {
                    return;
                }
            }
            Ok(_) if remove().is_ok() => return,
            Err(e) if e.kind() == io::ErrorKind::NotFound => return,
            _ => {}
        }
        // A failed cleanup must never stall a transfer or spawn a thread per file.
        static QUEUE: OnceLock<mpsc::SyncSender<Retry>> = OnceLock::new();
        let queue = QUEUE.get_or_init(|| {
            let (tx, rx) = mpsc::sync_channel(LIMIT);
            let _ = thread::Builder::new()
                .name("amigafm-stage-cleanup".into())
                .spawn(move || worker(rx));
            tx
        });
        let _ = queue.try_send(Retry {
            path: self.directory.clone(),
            expected: expected.clone(),
            remaining: ATTEMPTS,
        });
    }
}

fn worker(rx: mpsc::Receiver<Retry>) {
    let mut pending = Vec::new();
    loop {
        if pending.is_empty() {
            let Ok(job) = rx.recv() else { return };
            pending.push(job);
        }
        pending.extend(rx.try_iter().take(LIMIT - pending.len()));
        thread::sleep(Duration::from_millis(100));
        pending.retain_mut(|job| {
            job.remaining -= 1;
            match job.remove_empty() {
                Err(e)
                    if matches!(
                        e.kind(),
                        io::ErrorKind::PermissionDenied | io::ErrorKind::WouldBlock
                    ) || matches!(
                        e.raw_os_error().map(|n| n as u32),
                        Some(ERROR_SHARING_VIOLATION | ERROR_LOCK_VIOLATION)
                    ) =>
                {
                    job.remaining > 0
                }
                _ => false,
            }
        });
    }
}

impl Retry {
    fn remove_empty(&self) -> io::Result<()> {
        // Deny renames while comparing the identity. Windows checks emptiness
        // when marking this exact directory for deletion, without following links.
        let handle = fs::OpenOptions::new()
            .access_mode(DELETE | FILE_READ_ATTRIBUTES)
            .share_mode(FILE_SHARE_READ | FILE_SHARE_WRITE)
            .custom_flags(FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT)
            .open(&self.path)?;
        let now = LocalPathState::read_handle(&handle)?;
        if !self.expected.same_object(&now)
            && !(super::directory_publish::still_same(&self.expected, &now)
                && super::cloud_move::cloud_handle(&handle)?)
        {
            return Ok(());
        }
        let info = FILE_DISPOSITION_INFO { DeleteFile: 1 };
        if unsafe {
            SetFileInformationByHandle(
                handle.as_raw_handle(),
                FileDispositionInfo,
                (&raw const info).cast(),
                size_of::<FILE_DISPOSITION_INFO>() as u32,
            )
        } == 0
        {
            return Err(io::Error::last_os_error());
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn folder(name: &str) -> PathBuf {
        let root = crate::unique_temp_file_path("AmigaFmTests", name).unwrap();
        fs::create_dir(&root).unwrap();
        root
    }
    use std::time::Instant;

    // Between marking a directory for deletion and closing its last handle,
    // Windows answers "access denied", not "missing".
    fn gone(path: &std::path::Path) -> bool {
        match path.try_exists() {
            Ok(exists) => !exists,
            Err(error) if error.kind() == io::ErrorKind::PermissionDenied => false,
            Err(error) => panic!("{error}"),
        }
    }

    #[test]
    fn a_directory_still_open_elsewhere_disappears_after_a_successful_retry() {
        use windows_sys::Win32::Storage::FileSystem::FILE_SHARE_DELETE;
        let root = folder("stage-pending");
        let mut stage = LocalStage::new(&root.join("target")).unwrap();
        let job = Retry { path: stage.directory.clone(), expected: stage.identity.clone().unwrap(), remaining: 1 };
        stage.retain_previous = true;
        drop(stage);
        let other = fs::OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE)
            .custom_flags(FILE_FLAG_BACKUP_SEMANTICS)
            .open(&job.path)
            .unwrap();
        job.remove_empty().unwrap();
        assert_eq!(job.path.try_exists().unwrap_err().kind(), io::ErrorKind::PermissionDenied);
        assert!(!gone(&job.path));
        drop(other);
        assert!(gone(&job.path));
        fs::remove_dir(root).unwrap();
    }

    #[test]
    fn temporary_lock_is_retried_for_transfer_and_undo() {
        let root = folder("stage-retry");
        for empty_only in [false, true] {
            let mut stage = LocalStage::new(&root.join("target")).unwrap();
            let path = stage.directory.clone();
            let lock = fs::OpenOptions::new()
                .read(true)
                .share_mode(FILE_SHARE_READ | FILE_SHARE_WRITE)
                .custom_flags(FILE_FLAG_BACKUP_SEMANTICS)
                .open(&path)
                .unwrap();
            if empty_only {
                stage.retain_previous = true;
                stage.clean_up(true);
            }
            drop(stage);
            thread::sleep(Duration::from_millis(250));
            assert!(path.is_dir());
            drop(lock);
            let start = Instant::now();
            while !gone(&path) {
                assert!(start.elapsed() < Duration::from_secs(5));
                thread::sleep(Duration::from_millis(25));
            }
        }
        fs::remove_dir(root).unwrap();
    }

    #[test]
    fn retry_preserves_new_contents_and_replacement_directory() {
        let root = folder("stage-identity");
        let mut stage = LocalStage::new(&root.join("target")).unwrap();
        let job = Retry {
            path: stage.directory.clone(),
            expected: stage.identity.clone().unwrap(),
            remaining: 1,
        };
        stage.retain_previous = true;
        drop(stage);
        assert!(job.path.is_dir());
        let data = job.path.join("previous");
        fs::write(&data, b"saved").unwrap();
        assert!(job.remove_empty().is_err());
        assert_eq!(fs::read(&data).unwrap(), b"saved");
        let renamed = root.join("renamed");
        fs::rename(&job.path, &renamed).unwrap();
        fs::create_dir(&job.path).unwrap();
        job.remove_empty().unwrap();
        assert!(job.path.is_dir());
        assert_eq!(fs::read(renamed.join("previous")).unwrap(), b"saved");
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn retained_backup_and_substituted_stage_survive_drop() {
        let root = folder("stage-retained");
        let mut stage = LocalStage::new(&root.join("target")).unwrap();
        let backup = stage.directory.join("previous");
        fs::write(&backup, b"recover").unwrap();
        stage.retain_previous = true;
        drop(stage);
        assert_eq!(fs::read(&backup).unwrap(), b"recover");
        let other = LocalStage::new(&root.join("target")).unwrap();
        let path = other.directory.clone();
        fs::rename(&path, root.join("original")).unwrap();
        fs::create_dir(&path).unwrap();
        fs::write(path.join("user"), b"keep").unwrap();
        drop(other);
        assert_eq!(fs::read(path.join("user")).unwrap(), b"keep");
        fs::remove_dir_all(root).unwrap();
    }
}

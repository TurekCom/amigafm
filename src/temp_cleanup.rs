//! Files opened from an archive or a server get a working copy in TEMP. Remove it
//! a few seconds after the other program closes it. Whatever is left, also by an
//! interrupted operation, goes at the next start.
use super::*;
use std::os::windows::{fs::OpenOptionsExt, io::AsRawHandle};
use windows_sys::Wdk::Storage::FileSystem::{
    FileProcessIdsUsingFileInformation, NtQueryInformationFile,
};
use windows_sys::Win32::{
    Foundation::{ERROR_ALREADY_EXISTS, ERROR_SHARING_VIOLATION, GetLastError},
    Storage::FileSystem::{
        DELETE, FILE_ATTRIBUTE_ARCHIVE, FILE_ATTRIBUTE_NORMAL, FILE_DISPOSITION_INFO,
        FILE_FLAG_OPEN_REPARSE_POINT, FILE_READ_ATTRIBUTES, FileDispositionInfo,
        SetFileAttributesW, SetFileInformationByHandle,
    },
    System::{IO::IO_STATUS_BLOCK, RemoteDesktop::ProcessIdToSessionId, Threading::CreateMutexW},
    UI::WindowsAndMessaging::{FindWindowExW, GetWindowThreadProcessId},
};

const DAY: Duration = Duration::from_secs(24 * 3600);
const CHECK: Duration = Duration::from_secs(5);
const MARK: Duration = Duration::from_secs(1);
const CLIPBOARD: &str = "AmigaFmNativeClipboard";

// The user could have edited these copies and saved the changes only there.
const OPENED: [&str; 2] = ["AmigaFmNativeArchive", "AmigaFmNativeRemote"];
const INTERNAL: [&str; 7] = [
    "AmigaFmConversion",
    "AmigaFmNativeArchiveCreate",
    CLIPBOARD,
    "AmigaFmNativeElevated",
    "AmigaFmNativeRemoteBridge",
    "AmigaFmNativeTransfers",
    "AmigaFmPreview",
];

pub(super) fn start() {
    let alone = only_instance();
    let started = SystemTime::now();
    thread::spawn(move || {
        // Leave the disk to the panels while the program starts.
        thread::sleep(Duration::from_secs(20));
        let temp = std::env::temp_dir();
        // Nothing made before the only instance started can still be needed by it.
        // Skip it if the clock was set back meanwhile.
        if alone
            && started
                .elapsed()
                .is_ok_and(|age| age > Duration::from_secs(18))
        {
            sweep(&temp, started);
        }
        downloads::remove_finished_scratch(&temp.join(downloads::SCRATCH));
    });
}

/// Call it when the copy is ready, before another program opens it.
pub(super) fn remove_when_closed(path: &Path) {
    mark_unchanged(path);
    let path = path.to_owned();
    thread::spawn(move || watch(&path, CHECK, users));
}

// A program that only reads the file and closes it at once, like Notepad, cannot be
// tracked. Its copy waits for the next start. So does one opened by a scanner only.
fn watch(path: &Path, check: Duration, users: impl Fn(&Path) -> Users) {
    let mut held = 0;
    // Asking for the users takes a while, so do it often only at the beginning.
    for round in 0..40 {
        thread::sleep(if round < 15 { check / 5 } else { check });
        match users(path) {
            Users::Program => held += 1,
            Users::Service => (),
            Users::None => held = 0,
        }
        if held == 2 {
            break;
        }
    }
    if held < 2 {
        return;
    }
    let mut free = 0;
    while free < 3 {
        thread::sleep(check);
        free = if in_use(&open_alone(path)) {
            0
        } else {
            free + 1
        };
        if free == 3 && in_use(&remove_copy(path)) {
            free = 0;
        }
    }
}

fn in_use<T>(result: &io::Result<T>) -> bool {
    result
        .as_ref()
        .is_err_and(|error| error.raw_os_error() == Some(ERROR_SHARING_VIOLATION as i32))
}

#[derive(Debug, PartialEq)]
enum Users {
    None,
    // Like an antivirus, which reads the file before the program opens it.
    Service,
    Program,
}

// Asking for attributes only does not get in the way of a program opening the file.
fn users(path: &Path) -> Users {
    let Ok(file) = fs::OpenOptions::new()
        .access_mode(FILE_READ_ATTRIBUTES)
        .custom_flags(FILE_FLAG_OPEN_REPARSE_POINT)
        .open(path)
    else {
        return Users::None;
    };
    // The number of processes, then their identifiers.
    let mut list = [0usize; 64];
    let mut status: IO_STATUS_BLOCK = unsafe { std::mem::zeroed() };
    let result = unsafe {
        NtQueryInformationFile(
            file.as_raw_handle(),
            &mut status,
            list.as_mut_ptr().cast(),
            size_of_val(&list) as u32,
            FileProcessIdsUsingFileInformation,
        )
    };
    let count = list[0] as u32 as usize;
    if result != 0 {
        // When in doubt the file is in use.
        return Users::Service;
    }
    let mut users = Users::None;
    for &id in list[1..].iter().take(count) {
        if id != std::process::id() as usize {
            let mut session = 0;
            // Services run in session 0.
            if unsafe { ProcessIdToSessionId(id as u32, &mut session) } != 0 && session != 0 {
                return Users::Program;
            }
            users = Users::Service;
        }
    }
    users
}

// The mutex stays open until the process ends. Without it assume another instance.
fn only_instance() -> bool {
    let name = wide("Global\\AmigaFmNativeRunning");
    unsafe {
        let mutex = CreateMutexW(std::ptr::null(), 0, name.as_ptr());
        !mutex.is_null() && GetLastError() != ERROR_ALREADY_EXISTS && !older_version_runs()
    }
}

// Versions without the mutex.
fn older_version_runs() -> bool {
    let class = wide(MAIN_CLASS);
    let mut window = null_mut();
    loop {
        let mut process = 0;
        unsafe {
            window = FindWindowExW(null_mut(), window, class.as_ptr(), std::ptr::null());
            GetWindowThreadProcessId(window, &mut process);
        }
        if window.is_null() {
            return false;
        }
        if process != std::process::id() {
            return true;
        }
    }
}

/// Remember that nobody has changed this copy yet: it is dated a second before its
/// creation and has no archive attribute. Saving the file changes both. A program
/// that restores one of them still leaves the other. If marking fails, the copy stays.
fn mark_unchanged(path: &Path) {
    let _ = fs::OpenOptions::new()
        .write(true)
        .open(path)
        .and_then(|file| file.set_modified(file.metadata()?.created()? - MARK))
        .and_then(|()| clear_archive_attribute(path));
}

fn clear_archive_attribute(path: &Path) -> io::Result<()> {
    let attributes = match fs::metadata(path)?.file_attributes() & !FILE_ATTRIBUTE_ARCHIVE {
        0 => FILE_ATTRIBUTE_NORMAL,
        other => other,
    };
    if unsafe { SetFileAttributesW(path_wide(path).as_ptr(), attributes) } == 0 {
        return Err(io::Error::last_os_error());
    }
    Ok(())
}

fn sweep(temp: &Path, started: SystemTime) {
    for name in OPENED {
        for path in made_before(&temp.join(name), started) {
            if path.is_dir() {
                if let [file] = &entries(&path)[..] {
                    let _ = remove_copy(&file.path());
                }
                // Left when a program still had the folder open. Fails unless empty.
                let _ = fs::remove_dir(&path);
            } else {
                let _ = remove_unchanged(&path);
            }
        }
    }
    for name in INTERNAL {
        // Files copied from a server can still be pasted after a restart.
        let limit = if name == CLIPBOARD {
            started - DAY
        } else {
            started
        };
        for path in made_before(&temp.join(name), limit) {
            let _ = match fs::symlink_metadata(&path) {
                Ok(metadata) if metadata.is_dir() => fs::remove_dir_all(path),
                _ => fs::remove_file(path),
            };
        }
    }
    for entry in entries(temp) {
        let name = entry.file_name();
        if name.to_string_lossy().starts_with("AmigaFM-Update-")
            && entry
                .metadata()
                .and_then(|metadata| metadata.modified())
                .is_ok_and(|modified| modified < started)
        {
            remove_installer(&entry.path());
        }
    }
}

// Never follow a link in place of a directory.
pub(super) fn entries(folder: &Path) -> Vec<fs::DirEntry> {
    let is_folder = fs::symlink_metadata(folder).is_ok_and(|metadata| metadata.is_dir());
    match fs::read_dir(folder) {
        Ok(entries) if is_folder => entries.flatten().collect(),
        _ => Vec::new(),
    }
}

fn made_before(folder: &Path, limit: SystemTime) -> impl Iterator<Item = PathBuf> {
    entries(folder)
        .into_iter()
        .filter(move |entry| created(&entry.file_name()).is_some_and(|time| time < limit))
        .map(|entry| entry.path())
}

// Names come from unique_temp_file_path and start with the time in nanoseconds.
fn created(name: &OsStr) -> Option<SystemTime> {
    let (stamp, _) = name.to_str()?.split_once('_')?;
    if stamp.len() != 19 {
        return None;
    }
    UNIX_EPOCH.checked_add(Duration::from_nanos(stamp.parse().ok()?))
}

// A copy from an archive has its own folder. Anything else there was added by the
// user or another program, and then everything stays.
fn remove_copy(path: &Path) -> io::Result<()> {
    let folder = path.parent().filter(|folder| {
        folder
            .file_name()
            .is_some_and(|name| created(name).is_some())
    });
    if folder.is_some_and(|folder| entries(folder).len() != 1) {
        return Err(io::Error::other("other files in the folder"));
    }
    remove_unchanged(path)?;
    folder.map_or(Ok(()), fs::remove_dir)
}

// Fails while any program has the file open.
fn open_alone(path: &Path) -> io::Result<fs::File> {
    fs::OpenOptions::new()
        .access_mode(DELETE | FILE_READ_ATTRIBUTES)
        .share_mode(0)
        .custom_flags(FILE_FLAG_OPEN_REPARSE_POINT)
        .open(path)
}

// Nobody can save the file between the check and the removal.
fn remove_unchanged(path: &Path) -> io::Result<()> {
    let file = open_alone(path)?;
    let metadata = file.metadata()?;
    if !metadata.is_file()
        || metadata.file_attributes() & FILE_ATTRIBUTE_ARCHIVE != 0
        || metadata.modified()? + MARK != metadata.created()?
    {
        return Err(io::Error::other("changed or not a copy"));
    }
    let info = FILE_DISPOSITION_INFO { DeleteFile: 1 };
    let removed = unsafe {
        SetFileInformationByHandle(
            file.as_raw_handle(),
            FileDispositionInfo,
            (&raw const info).cast(),
            size_of_val(&info) as u32,
        )
    };
    if removed == 0 {
        return Err(io::Error::last_os_error());
    }
    Ok(())
}

fn remove_installer(folder: &Path) {
    let files = entries(folder);
    if files.iter().all(|file| {
        let name = file.file_name();
        let name = name.to_string_lossy();
        name.starts_with("AmigaFM-Setup-") && name.ends_with(".exe")
    }) {
        for file in files {
            let _ = fs::remove_file(file.path());
        }
        let _ = fs::remove_dir(folder);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn write(path: &Path) {
        fs::create_dir_all(path.parent().unwrap()).unwrap();
        fs::write(path, b"x").unwrap();
    }

    fn copy(folder: &Path, now: SystemTime, id: &str) -> PathBuf {
        let stamp = now.duration_since(UNIX_EPOCH).unwrap().as_nanos();
        let path = folder.join(format!("{stamp}_{id}")).join("a.txt");
        write(&path);
        mark_unchanged(&path);
        path
    }

    #[test]
    fn old_copies_go_but_edited_new_and_foreign_ones_stay() {
        let temp = tempfile::tempdir().unwrap();
        let now = SystemTime::now();
        let archive = temp.path().join("AmigaFmNativeArchive");
        let viewed = copy(&archive, now, "viewed");
        // Saved at once, with the old date restored, as tag editors do.
        let edited = copy(&archive, now, "edited");
        let date = fs::metadata(&edited).unwrap().modified().unwrap();
        fs::write(&edited, b"my changes").unwrap();
        let file = fs::OpenOptions::new().write(true).open(&edited).unwrap();
        file.set_modified(date).unwrap();
        drop(file);
        // Saved by a program that restores the attributes.
        let restored = copy(&archive, now, "restored");
        thread::sleep(Duration::from_millis(20));
        fs::write(&restored, b"my changes").unwrap();
        clear_archive_attribute(&restored).unwrap();
        // Unpacked by Explorer next to a copy.
        let shared = copy(&archive, now, "shared");
        let unpacked = shared.with_file_name("b.txt");
        write(&unpacked);
        mark_unchanged(&unpacked);
        let foreign = archive.join("5_notes").join("a.txt");
        write(&foreign);
        mark_unchanged(&foreign);
        let empty = copy(&archive, now, "empty");
        fs::remove_file(&empty).unwrap();
        let preview = copy(&temp.path().join("AmigaFmPreview"), now, "left");
        let pasted = copy(&temp.path().join(CLIPBOARD), now, "staging");
        let setup = temp
            .path()
            .join("AmigaFM-Update-1-2/AmigaFM-Setup-0.6.4.exe");
        write(&setup);
        let notes = temp.path().join("AmigaFM-Update-1-3/notes.txt");
        write(&notes);

        sweep(temp.path(), now);
        assert!(viewed.exists() && preview.exists() && setup.exists());
        sweep(temp.path(), now + DAY / 2);
        for path in [&viewed, &empty, &preview, &setup] {
            assert!(!path.parent().unwrap().exists(), "{}", path.display());
        }
        assert!(pasted.exists());
        sweep(temp.path(), now + 2 * DAY);
        assert!(!pasted.exists());
        for path in [&shared, &unpacked, &foreign, &notes] {
            assert!(path.exists(), "{}", path.display());
        }
        for path in [&edited, &restored] {
            assert_eq!(fs::read(path).unwrap(), b"my changes");
        }
    }

    #[test]
    fn a_copy_open_in_another_program_stays() {
        let temp = tempfile::tempdir().unwrap();
        let now = SystemTime::now();
        let used = copy(&temp.path().join("AmigaFmNativeArchive"), now, "used");
        // This handle even allows others to delete the file.
        let handle = fs::File::open(&used).unwrap();
        sweep(temp.path(), now + DAY);
        assert!(used.exists());
        drop(handle);
        sweep(temp.path(), now + DAY);
        assert!(!used.exists());
    }

    #[test]
    fn a_copy_goes_soon_after_the_other_program_closes_it() {
        let temp = tempfile::tempdir().unwrap();
        let check = Duration::from_millis(50);
        let path = copy(temp.path(), SystemTime::now(), "played");
        let edited = copy(temp.path(), SystemTime::now(), "edited");
        let mut player = Command::new("ping")
            .args(["-n", "60", "127.0.0.1"])
            .stdin(fs::File::open(&path).unwrap())
            .stdout(Stdio::null())
            .spawn()
            .unwrap();
        assert!(users(&path) == Users::Program && users(&edited) == Users::None);
        thread::scope(|scope| {
            let watching = scope.spawn(|| watch(&path, check, users));
            thread::sleep(20 * check);
            assert!(path.exists() && !watching.is_finished());
            player.kill().unwrap();
            player.wait().unwrap();
        });
        assert!(!path.parent().unwrap().exists());

        fs::write(&edited, b"my changes").unwrap();
        let round = std::cell::Cell::new(0);
        watch(&edited, Duration::ZERO, |_| {
            round.set(round.get() + 1);
            if round.get() < 5 {
                Users::Program
            } else {
                Users::None
            }
        });
        assert!(edited.exists());
    }

    #[test]
    fn a_copy_read_for_a_moment_or_scanned_waits_for_the_next_start() {
        let temp = tempfile::tempdir().unwrap();
        let path = copy(temp.path(), SystemTime::now(), "read");
        let round = std::cell::Cell::new(0);
        watch(&path, Duration::ZERO, |_| {
            round.set(round.get() + 1);
            match round.get() {
                2 => Users::Program,
                4..10 => Users::Service,
                _ => Users::None,
            }
        });
        assert!(path.exists());
    }
}

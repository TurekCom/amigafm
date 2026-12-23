use std::collections::HashSet;
use std::ffi::OsString;
use std::io;
use std::mem::size_of;
use std::os::windows::ffi::OsStringExt;
use std::path::PathBuf;
use std::ptr::null_mut;

use windows_sys::Win32::Foundation::{GlobalFree, HGLOBAL, HWND};
use windows_sys::Win32::System::DataExchange::{
    CloseClipboard, EmptyClipboard, GetClipboardData, GetClipboardSequenceNumber,
    IsClipboardFormatAvailable, OpenClipboard, RegisterClipboardFormatW, SetClipboardData,
};
use windows_sys::Win32::System::Memory::{
    GMEM_MOVEABLE, GlobalAlloc, GlobalLock, GlobalSize, GlobalUnlock,
};
use windows_sys::Win32::UI::Shell::DragQueryFileW;

use super::{RemoteLocation, path_wide, wide};

const CF_HDROP: u32 = 15;
const DROPEFFECT_COPY: u32 = 1;
const DROPEFFECT_MOVE: u32 = 2;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum ClipboardOperation {
    Copy,
    Move,
}

#[derive(Clone)]
pub(super) struct ClipboardEntry {
    pub source: PathBuf,
    pub system: PathBuf,
}

#[derive(Clone)]
pub(super) struct AppClipboardState {
    pub operation: ClipboardOperation,
    pub source_panel_index: Option<usize>,
    pub source_remote: Option<RemoteLocation>,
    pub entries: Vec<ClipboardEntry>,
    pub staging_dir: Option<PathBuf>,
    pub clipboard_sequence: u32,
}

pub(super) struct RemoteClipboardStaging {
    pub(super) directory: PathBuf,
    pub(super) paths: Vec<PathBuf>,
    keep: bool,
}

impl RemoteClipboardStaging {
    pub(super) fn new(targets: &[PathBuf]) -> io::Result<Self> {
        let directory = super::unique_temp_file_path("AmigaFmNativeClipboard", "staging")?;
        let mut names = HashSet::new();
        let paths = targets.iter()
            .map(|target| super::unique_staging_destination(&directory, target, &mut names))
            .collect::<io::Result<_>>()?;
        std::fs::create_dir(&directory)?;
        Ok(Self { directory, paths, keep: false })
    }

    pub(super) fn keep(mut self) -> (PathBuf, Vec<PathBuf>) {
        self.keep = true;
        (std::mem::take(&mut self.directory), std::mem::take(&mut self.paths))
    }
}

impl Drop for RemoteClipboardStaging {
    fn drop(&mut self) {
        if !self.keep {
            let _ = std::fs::remove_dir_all(&self.directory);
        }
    }
}

impl AppClipboardState {
    /// Returns true if there is no longer an active clipboard owned by this transaction.
    pub(super) fn finish_cut(
        &mut self,
        committed: &HashSet<PathBuf>,
        publish: impl FnOnce(u32, &[PathBuf], ClipboardOperation) -> io::Result<Option<u32>>,
    ) -> io::Result<bool> {
        let previous_count = self.entries.len();
        self.entries
            .retain(|entry| !committed.contains(&entry.source));
        if self.entries.len() == previous_count {
            return Ok(false);
        }
        let paths: Vec<_> = self
            .entries
            .iter()
            .map(|entry| entry.system.clone())
            .collect();
        let system_operation = if self.source_remote.is_some() {
            ClipboardOperation::Copy
        } else {
            ClipboardOperation::Move
        };
        match publish(self.clipboard_sequence, &paths, system_operation)? {
            Some(sequence) => {
                self.clipboard_sequence = sequence;
                Ok(self.entries.is_empty())
            }
            None => Ok(true),
        }
    }
}

struct ClipboardAccess;

pub(super) unsafe fn text(owner: HWND) -> Option<String> {
    let _access = ClipboardAccess::open(owner).ok()?;
    let handle = GetClipboardData(13); // CF_UNICODETEXT
    if handle.is_null() { return None; }
    let size = GlobalSize(handle) / 2;
    if !(1..=32769).contains(&size) { return None; }
    let ptr = GlobalLock(handle).cast::<u16>();
    if ptr.is_null() { return None; }
    let data = std::slice::from_raw_parts(ptr, size);
    let text = data.iter().position(|&n| n == 0).and_then(|n| String::from_utf16(&data[..n]).ok());
    GlobalUnlock(handle);
    text
}

// Other clipboard listeners can hold the clipboard briefly just after a
// change. Bound the total wait and never empty a newer clipboard on retry.
fn try_open(mut open: impl FnMut() -> io::Result<()>, mut wait: impl FnMut(u64)) -> io::Result<()> {
    for delay in [5, 10, 15, 20, 30] {
        match open() {
            Ok(()) => return Ok(()),
            Err(error) if matches!(error.raw_os_error(), Some(0 | 5)) => wait(delay),
            Err(error) => return Err(error),
        }
    }
    open().map_err(|error| match error.raw_os_error() {
        Some(0 | 5) => io::Error::other("Schowek jest zajęty. Spróbuj ponownie."),
        _ => error,
    })
}

impl ClipboardAccess {
    unsafe fn open(owner: HWND) -> io::Result<Self> {
        try_open(
            || if OpenClipboard(owner) != 0 { Ok(()) } else { Err(io::Error::last_os_error()) },
            |ms| std::thread::sleep(std::time::Duration::from_millis(ms)),
        )?;
        Ok(Self)
    }
}

impl Drop for ClipboardAccess {
    fn drop(&mut self) {
        unsafe { CloseClipboard() };
    }
}

struct TransferMemory(HGLOBAL);

impl TransferMemory {
    unsafe fn with_bytes(size: usize, write: impl FnOnce(*mut u8)) -> io::Result<Self> {
        let handle = GlobalAlloc(GMEM_MOVEABLE, size);
        if handle.is_null() {
            return Err(io::Error::last_os_error());
        }
        let memory = Self(handle);
        let pointer = GlobalLock(handle).cast::<u8>();
        if pointer.is_null() {
            return Err(io::Error::last_os_error());
        }
        write(pointer);
        GlobalUnlock(handle);
        Ok(memory)
    }

    unsafe fn transfer(&mut self, format: u32) -> io::Result<()> {
        if SetClipboardData(format, self.0).is_null() {
            return Err(io::Error::last_os_error());
        }
        self.0 = null_mut();
        Ok(())
    }
}

impl Drop for TransferMemory {
    fn drop(&mut self) {
        if !self.0.is_null() {
            unsafe { GlobalFree(self.0) };
        }
    }
}

#[repr(C)]
struct DropFilesHeader {
    offset: u32,
    x: i32,
    y: i32,
    non_client: i32,
    unicode: i32,
}

fn preferred_drop_effect_format() -> u32 {
    unsafe { RegisterClipboardFormatW(wide("Preferred DropEffect").as_ptr()) }
}

pub(super) fn has_file_paths() -> bool {
    unsafe { IsClipboardFormatAvailable(CF_HDROP) != 0 }
}

/// Passing an expected sequence preserves clipboard content added during an operation.
/// In that case an empty selection consumes the cut.
pub(super) unsafe fn publish(
    owner: HWND,
    paths: &[PathBuf],
    operation: ClipboardOperation,
    expected: Option<u32>,
) -> io::Result<Option<u32>> {
    let sequence = expected.unwrap_or_else(|| GetClipboardSequenceNumber());
    let formats = if paths.is_empty() {
        if expected.is_none() {
            return Err(io::Error::other("brak elementów do schowka"));
        }
        None
    } else {
        let format = preferred_drop_effect_format();
        if format == 0 {
            return Err(io::Error::last_os_error());
        }
        let value = match operation {
            ClipboardOperation::Copy => DROPEFFECT_COPY,
            ClipboardOperation::Move => DROPEFFECT_MOVE,
        };
        let effect = TransferMemory::with_bytes(size_of::<u32>(), |pointer| {
            pointer.cast::<u32>().write(value);
        })?;
        let mut path_list: Vec<u16> = paths.iter().flat_map(|path| path_wide(path)).collect();
        path_list.push(0);
        let offset = size_of::<DropFilesHeader>();
        let files =
            TransferMemory::with_bytes(offset + size_of::<u16>() * path_list.len(), |pointer| {
                pointer.cast::<DropFilesHeader>().write(DropFilesHeader {
                    offset: offset as u32,
                    x: 0,
                    y: 0,
                    non_client: 0,
                    unicode: 1,
                });
                pointer
                    .add(offset)
                    .cast::<u16>()
                    .copy_from_nonoverlapping(path_list.as_ptr(), path_list.len());
            })?;
        Some((format, effect, files))
    };

    let _clipboard = ClipboardAccess::open(owner)?;
    if GetClipboardSequenceNumber() != sequence {
        return Ok(None);
    }
    if EmptyClipboard() == 0 {
        return Err(io::Error::last_os_error());
    }
    if let Some((format, mut effect, mut files)) = formats {
        effect.transfer(format)?;
        files.transfer(CF_HDROP)?;
    }
    Ok(Some(GetClipboardSequenceNumber()))
}

pub(super) unsafe fn read(owner: HWND) -> io::Result<Option<AppClipboardState>> {
    let sequence = GetClipboardSequenceNumber();
    let _clipboard = ClipboardAccess::open(owner)?;
    if GetClipboardSequenceNumber() != sequence {
        return Err(io::Error::other("Zawartość schowka się zmieniła. Sprawdź ją przed wklejeniem."));
    }
    if !has_file_paths() {
        return Ok(None);
    }
    let handle = GetClipboardData(CF_HDROP);
    if handle.is_null() {
        return Ok(None);
    }
    let count = DragQueryFileW(handle, u32::MAX, null_mut(), 0);
    let mut entries = Vec::new();
    for index in 0..count {
        let length = DragQueryFileW(handle, index, null_mut(), 0);
        let Some(capacity) = length.checked_add(1).filter(|_| length != 0) else {
            continue;
        };
        let mut buffer = vec![0u16; capacity as usize];
        let copied = DragQueryFileW(handle, index, buffer.as_mut_ptr(), capacity);
        if copied == length {
            let source = PathBuf::from(OsString::from_wide(
                &buffer[..copied as usize],
            ));
            entries.push(ClipboardEntry { system: source.clone(), source });
        }
    }

    let effect = preferred_drop_effect_format();
    let handle = if effect != 0 && IsClipboardFormatAvailable(effect) != 0 {
        GetClipboardData(effect)
    } else {
        null_mut()
    };
    let mut operation = ClipboardOperation::Copy;
    if !handle.is_null() && GlobalSize(handle) >= size_of::<u32>() {
        let value = GlobalLock(handle).cast::<u32>();
        if !value.is_null() {
            if *value == DROPEFFECT_MOVE {
                operation = ClipboardOperation::Move;
            }
            GlobalUnlock(handle);
        }
    }
    Ok(Some(AppClipboardState {
        operation,
        source_panel_index: None,
        source_remote: None,
        entries,
        staging_dir: None,
        clipboard_sequence: GetClipboardSequenceNumber(),
    }))
}

#[cfg(test)]
mod tests {
    #[test]
    fn clipboard_open_retries_only_temporary_contention_and_stops() {
        let mut calls = 0;
        let mut waited = 0;
        super::try_open(|| {
            calls += 1;
            if calls < 4 { Err(std::io::Error::from_raw_os_error(5)) } else { Ok(()) }
        }, |ms| waited += ms).unwrap();
        assert_eq!((calls, waited), (4, 30));
        let mut waited = 0;
        let error = super::try_open(|| Err(std::io::Error::from_raw_os_error(5)), |ms| waited += ms).unwrap_err();
        assert_eq!(waited, 80);
        assert!(error.to_string().contains("zajęty"));
        let other = super::try_open(|| Err(std::io::Error::from_raw_os_error(6)), |_| panic!()).unwrap_err();
        assert_eq!(other.raw_os_error(), Some(6));
    }

    use super::*;

    #[test]
    fn remote_staging_preserves_valid_names_and_cleans_unpublished_data() {
        let paths = ["Katalog/Notatka Ż %20.txt", "Inny/notatka ż %20.txt", "Katalog/NUL.txt"]
            .map(PathBuf::from);
        let staging = RemoteClipboardStaging::new(&paths).unwrap();
        assert_eq!(
            staging.paths.iter().map(|path| path.file_name().unwrap().to_string_lossy()).collect::<Vec<_>>(),
            ["Notatka Ż %20.txt", "notatka ż %20-2.txt", "_NUL.txt"],
        );
        std::fs::write(&staging.paths[0], b"unpublished test data").unwrap();
        let directory = staging.directory.clone();
        drop(staging);
        assert!(!directory.exists());
    }

    fn cut() -> AppClipboardState {
        AppClipboardState {
            operation: ClipboardOperation::Move,
            source_panel_index: Some(0),
            source_remote: None,
            staging_dir: None,
            clipboard_sequence: 26,
            entries: ["Wykonano.txt", "Pozostaje.txt"]
                .into_iter()
                .map(|name| ClipboardEntry {
                    source: PathBuf::from(name),
                    system: PathBuf::from(name),
                })
                .collect(),
        }
    }

    #[test]
    fn a_partial_cut_publishes_only_remaining_paths_and_the_next_move_consumes_it() {
        let mut clipboard = cut();
        let first = clipboard.entries[0].source.clone();
        let second = clipboard.entries[1].source.clone();
        assert!(
            !clipboard
                .finish_cut(&HashSet::from([first]), |sequence, paths, operation| {
                    assert_eq!(sequence, 26);
                    assert_eq!(paths, [second.clone()]);
                    assert_eq!(operation, ClipboardOperation::Move);
                    Ok(Some(27))
                })
                .unwrap()
        );
        assert_eq!(clipboard.entries.len(), 1);
        assert!(
            clipboard
                .finish_cut(&HashSet::from([second]), |sequence, paths, _| {
                    assert_eq!(sequence, 27);
                    assert!(paths.is_empty());
                    Ok(Some(28))
                })
                .unwrap()
        );
    }

    #[test]
    fn an_unchanged_cut_does_not_touch_the_system_clipboard() {
        let mut clipboard = cut();
        assert!(
            !clipboard
                .finish_cut(&HashSet::new(), |_, _, _| panic!(
                    "clipboard must not be rewritten"
                ))
                .unwrap()
        );
        assert_eq!(clipboard.entries.len(), 2);
        assert_eq!(clipboard.clipboard_sequence, 26);
    }

    #[test]
    fn replacement_and_failure_preserve_the_newer_clipboard_or_the_remaining_internal_paths() {
        let mut clipboard = cut();
        let committed = HashSet::from([clipboard.entries[0].source.clone()]);
        assert!(
            clipboard
                .clone()
                .finish_cut(&committed, |_, _, _| Ok(None))
                .unwrap()
        );
        assert!(
            clipboard
                .finish_cut(&committed, |_, _, _| Err(io::Error::other(
                    "locked clipboard"
                )))
                .is_err()
        );
        assert_eq!(clipboard.entries.len(), 1);
        assert_eq!(clipboard.entries[0].source, PathBuf::from("Pozostaje.txt"));
        assert_eq!(clipboard.clipboard_sequence, 26);
    }

    #[test]
    fn a_remote_cut_updates_the_system_with_the_remaining_staged_copies() {
        let mut clipboard = cut();
        let resource = crate::NetworkResource::default();
        clipboard.source_remote = Some(RemoteLocation {
            original_resource: resource.clone(),
            resource,
            path: PathBuf::from("/"),
            sftp_privilege_mode: crate::SftpPrivilegeMode::Normal,
        });
        let staged = PathBuf::from(r"C:\Próba\Pozostaje.txt");
        clipboard.entries[1].system = staged.clone();
        let committed = HashSet::from([clipboard.entries[0].source.clone()]);
        assert!(
            !clipboard
                .finish_cut(&committed, |_, paths, operation| {
                    assert_eq!(paths, [staged]);
                    assert_eq!(operation, ClipboardOperation::Copy);
                    Ok(Some(27))
                })
                .unwrap()
        );
    }
}

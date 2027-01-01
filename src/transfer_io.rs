pub(super) mod cloud_move;
mod stage_cleanup;
mod directory_publish;
mod cloud_staging;
mod cloud_tree;

use std::sync::atomic::AtomicU64;

use std::os::windows::{
    ffi::{OsStrExt, OsStringExt},
    fs::OpenOptionsExt,
    io::AsRawHandle,
};
use super::remote_connections::RemoteConnections;
use std::{borrow::Cow, collections::BTreeMap, ffi::OsString, mem::size_of};
use windows_sys::Win32::Storage::FileSystem::{
    CopyFileExW,
    BY_HANDLE_FILE_INFORMATION, DELETE, FILE_ATTRIBUTE_DIRECTORY, FILE_ATTRIBUTE_REPARSE_POINT,
    FILE_BASIC_INFO, FILE_FLAG_BACKUP_SEMANTICS, FILE_FLAG_OPEN_REPARSE_POINT, FILE_READ_ATTRIBUTES, FILE_RENAME_INFO,
    FILE_SHARE_DELETE, FILE_SHARE_READ, FILE_SHARE_WRITE, FileBasicInfo, FileRenameInfo, GetFileInformationByHandle, GetFileInformationByHandleEx,
    GetFinalPathNameByHandleW, MoveFileExW,
    SetFileInformationByHandle,
};
use windows_sys::Win32::System::WindowsProgramming::{PROGRESS_CANCEL, PROGRESS_CONTINUE};

use super::*;

static NEXT_STAGE: AtomicU64 = AtomicU64::new(0);

struct LocalStage {
    identity: Option<LocalPathState>,
    directory: PathBuf,
    retain_previous: bool,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub(super) struct LocalPathState {
    volume: u32,
    file_index: [u32; 2],
    creation_time: [u32; 2],
    write_time: [u32; 2],
    size: [u32; 2],
    kind: u32,
}

impl LocalPathState {
    pub(super) fn regular_file(path: &Path) -> io::Result<Option<Self>> {
        let state = Self::read(path)?;
        Ok((state.kind == 0).then_some(state))
    }

    pub(super) fn read(path: &Path) -> io::Result<Self> {
        Self::read_handle(&Self::open_metadata(path)?)
    }

    fn open_metadata(path: &Path) -> io::Result<fs::File> {
        fs::OpenOptions::new()
            .access_mode(FILE_READ_ATTRIBUTES)
            .share_mode(FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE)
            .custom_flags(FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT)
            .open(path)
    }

    pub(super) fn read_handle(file: &fs::File) -> io::Result<Self> {
        let mut info: BY_HANDLE_FILE_INFORMATION = unsafe { std::mem::zeroed() };
        if unsafe { GetFileInformationByHandle(file.as_raw_handle(), &mut info) } == 0 {
            return Err(io::Error::last_os_error());
        }
        Ok(Self {
            volume: info.dwVolumeSerialNumber,
            file_index: [info.nFileIndexHigh, info.nFileIndexLow],
            creation_time: [info.ftCreationTime.dwHighDateTime, info.ftCreationTime.dwLowDateTime],
            write_time: [
                info.ftLastWriteTime.dwHighDateTime,
                info.ftLastWriteTime.dwLowDateTime,
            ],
            size: [info.nFileSizeHigh, info.nFileSizeLow],
            kind: info.dwFileAttributes & (FILE_ATTRIBUTE_DIRECTORY | FILE_ATTRIBUTE_REPARSE_POINT),
        })
    }

    pub(super) fn is_directory(&self) -> bool {
        self.kind & FILE_ATTRIBUTE_DIRECTORY != 0
    }

    pub(super) fn supports_undo(&self) -> bool {
        self.file_index != [0, 0] && self.kind & FILE_ATTRIBUTE_REPARSE_POINT == 0
    }

    pub(super) fn same_object(&self, other: &Self) -> bool {
        self.same_volume(other) && self.file_index == other.file_index
            && self.creation_time == other.creation_time && self.kind == other.kind
    }

    pub(super) fn file_identity(&self) -> Option<(u32, [u32; 2])> {
        self.supports_undo().then_some((self.volume, self.file_index))
    }

    pub(super) fn same_renamed_version(&self, other: &Self) -> bool {
        self.same_volume(other) && self.file_index == other.file_index && self.kind == other.kind
            && self.write_time == other.write_time && self.size == other.size
    }

    pub(super) fn same_volume(&self, other: &Self) -> bool {
        self.volume == other.volume
    }
}

impl LocalStage {
    fn new(destination: &Path) -> io::Result<Self> {
        let parent = destination
            .parent()
            .ok_or_else(|| io::Error::other("Brak folderu docelowego"))?;
        loop {
            let sequence = NEXT_STAGE.fetch_add(1, Ordering::Relaxed);
            let directory = parent.join(format!(
                ".amigafm-transfer-{}-{sequence}.tmp",
                std::process::id()
            ));
            match fs::create_dir(&directory) {
                Ok(()) => {
                    let identity = LocalPathState::read(&directory).ok()
                        .filter(|s| s.is_directory() && s.supports_undo());
                    return Ok(Self {
                        identity,
                        directory,
                        retain_previous: false,
                    });
                }
                Err(error) if error.kind() == io::ErrorKind::AlreadyExists => {}
                Err(error) => return Err(error),
            }
        }
    }

    fn payload(&self) -> PathBuf {
        self.directory.join("payload")
    }

    fn commit(&mut self, destination: &Path, replace: Option<LocalPathState>) -> io::Result<()> {
        let Some(expected) = replace else {
            return rename_new(&self.payload(), destination);
        };
        if !path_exists(destination)? {
            return rename_new(&self.payload(), destination);
        }
        self.replace_existing(destination, &expected)
    }

    fn replace_existing(&mut self, destination: &Path, expected: &LocalPathState) -> io::Result<()> {
        let payload = self.payload();
        self.replace_existing_with(destination, expected, || rename_new(&payload, destination))
    }

    fn replace_existing_with(
        &mut self, destination: &Path, expected: &LocalPathState, publish: impl FnOnce() -> io::Result<()>,
    ) -> io::Result<()> {
        let previous = self.directory.join("previous");
        rename_new(destination, &previous)?;
        let result = if LocalPathState::read(&previous).is_ok_and(|state| &state == expected) {
            publish()
        } else {
            Err(io::Error::other(
                "Pozycja docelowa zmieniła się od czasu potwierdzenia. Rozpocznij operację ponownie.",
            ))
        };
        if let Err(error) = result {
            if let Err(rollback) = rename_new(&previous, destination) {
                self.retain_previous = true;
                return Err(io::Error::other(format!(
                    "Nie zapisano nowej wersji. {error}. Poprzednią wersję zachowano w {}. {rollback}",
                    previous.display()
                )));
            }
            return Err(error);
        }
        Ok(())
    }

    fn commit_replacement(
        &mut self, destination: &Path, original: file_undo::Origin, expected: &LocalPathState, cancel: &AtomicBool,
    ) -> io::Result<file_undo::ReplacementBackup> {
        let bin = recycle_bin::RecycleBin::open()?;
        let before = CopySnapshot::read_path(destination, cancel)?;
        let backup_folder = self.directory.join("previous");
        fs::create_dir(&backup_folder)?;
        let backup = backup_folder.join(destination.file_name().unwrap());
        let parent = LocalPathState::read(&backup_folder)?;
        if cancel.load(Ordering::Acquire) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        rename_checked_for_undo(destination, &backup, expected, &parent)?;
        self.retain_previous = true;
        // Once the old entry is recycled, finish publishing or restore it before honoring cancellation.
        let finishing = AtomicBool::new(false);
        let preserved = (|| {
            let file = LocalPathState::open_metadata(&backup)?;
            let snapshot = CopySnapshot::capture(&backup, &file, cancel)?;
            if !before.matches_moved_tree(&snapshot) {
                return Err(copy_changed(destination));
            }
            let path = recycle_shell_path(&backup, &snapshot.root)?;
            drop(file);
            let recycled = bin.recycle_with_path(&path)?.ok_or_else(||
                io::Error::other("Windows nie podał położenia poprzedniej wersji w Koszu"))?;
            let file = LocalPathState::open_metadata(&recycled)?;
            let recycled_snapshot = CopySnapshot::capture(&recycled, &file, &finishing)?;
            if !snapshot.matches_moved_tree(&recycled_snapshot) {
                return Err(copy_changed(destination));
            }
            original.recycled_step(recycled, Some(recycled_snapshot))
                .ok_or_else(|| io::Error::other("Nie udało się potwierdzić poprzedniej wersji w Koszu Windows"))
        })();
        let previous = match preserved {
            Ok(previous) => previous,
            Err(error) if path_exists(&backup)? => {
                if let Err(rollback) = rename_new(&backup, destination) {
                    return Err(io::Error::other(format!("Nie zapisano nowej wersji. {error}. Poprzednią wersję zachowano w {}. {rollback}", backup.display())));
                }
                self.retain_previous = false;
                return Err(error);
            }
            Err(error) => {
                self.retain_previous = false;
                return Err(io::Error::other(format!("Nie zapisano nowej wersji. {error}. Sprawdź poprzednią wersję w Koszu Windows.")));
            }
        };
        self.retain_previous = false;
        if let Err(error) = rename_new(&self.payload(), destination) {
            if let Err(rollback) = previous.recover_before_publication() {
                return Err(io::Error::other(format!("Nie zapisano nowej wersji. {error}. Poprzednia wersja jest w Koszu Windows. {rollback}")));
            }
            return Err(error);
        }
        Ok(file_undo::ReplacementBackup { previous, before })
    }
}

pub(super) fn write_converted_file(
    destination: &Path,
    contents: &[u8],
    keep_both: bool,
    canceled: &AtomicBool,
) -> io::Result<PathBuf> {
    stage_converted_file(destination, keep_both, canceled, |path| fs::write(path, contents))
}

pub(super) fn stage_converted_file(
    destination: &Path,
    keep_both: bool,
    canceled: &AtomicBool,
    write_output: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<PathBuf> {
    let check_canceled = || {
        if canceled.load(Ordering::Acquire) {
            Err(io::Error::from(io::ErrorKind::Interrupted))
        } else {
            Ok(())
        }
    };
    check_canceled()?;
    if !keep_both && path_exists(destination)? {
        return Err(io::Error::new(io::ErrorKind::AlreadyExists, "Plik docelowy już istnieje."));
    }
    let mut stage = LocalStage::new(destination)?;
    let payload = stage.payload();
    write_output(&payload)?;
    fs::OpenOptions::new().write(true).open(&payload)?.sync_all()?;
    check_canceled()?;
    match stage.commit(destination, None) {
        Ok(()) => Ok(destination.to_path_buf()),
        Err(_) if keep_both && path_exists(destination)? => {
            numbered_copy(&stage.payload(), destination, || canceled.load(Ordering::Acquire))?
                .ok_or_else(|| io::Error::from(io::ErrorKind::Interrupted))
        }
        Err(error) => Err(error),
    }
}

fn numbered_copy(
    staged: &Path,
    destination: &Path,
    canceled: impl Fn() -> bool,
) -> io::Result<Option<PathBuf>> {
    numbered_copy_with(staged, destination, &canceled, |path| {
        directory_publish::publish(staged, path, &canceled)
    })
}

fn numbered_copy_with(
    staged: &Path,
    destination: &Path,
    canceled: impl Fn() -> bool,
    move_to: impl Fn(&Path) -> io::Result<()>,
) -> io::Result<Option<PathBuf>> {
    let name = destination
        .file_name()
        .ok_or_else(|| io::Error::other("Brak nazwy pozycji docelowej"))?;
    let extension = if fs::symlink_metadata(staged)?.is_dir() {
        None
    } else {
        destination.extension()
    };
    let base = if extension.is_some() {
        destination.file_stem().unwrap_or(name)
    } else {
        name
    };
    for number in 2..=u64::MAX {
        if canceled() {
            return Ok(None);
        }
        let suffix = format!(" ({number})");
        let copy_name = filename_with_suffix(base, &suffix, extension)?;
        let alternative = destination.with_file_name(copy_name);
        if path_exists(&alternative)? {
            continue;
        }
        if canceled() {
            return Ok(None);
        }
        match move_to(&alternative) {
            Ok(()) => return Ok(Some(alternative)),
            Err(error) if error.kind() == io::ErrorKind::AlreadyExists => {}
            Err(_) if path_exists(&alternative)? => {}
            Err(error) => return Err(error),
        }
    }
    Err(io::Error::other("Nie znaleziono wolnej nazwy dla kopii"))
}

pub(super) fn filename_with_suffix(
    base: &OsStr,
    suffix: &str,
    extension: Option<&OsStr>,
) -> io::Result<OsString> {
    let extension_length = extension.map_or(0, |extension| 1 + extension.encode_wide().count());
    // Keep the new component within the Windows file name limit, including its suffix.
    let available = 255usize.saturating_sub(extension_length + suffix.encode_utf16().count());
    if available == 0 {
        return Err(io::Error::other(
            "Za długie rozszerzenie pliku, aby dodać numer do nazwy",
        ));
    }
    let base: Vec<u16> = base.encode_wide().collect();
    let mut end = base.len().min(available);
    if end < base.len() && end > 0 && (0xD800..=0xDBFF).contains(&base[end - 1]) {
        end -= 1;
    }
    let mut name = OsString::from_wide(&base[..end]);
    name.push(suffix);
    if let Some(extension) = extension {
        name.push(".");
        name.push(extension);
    }
    Ok(name)
}

impl Drop for LocalStage {
    fn drop(&mut self) {
        if !self.retain_previous {
            self.clean_up(false);
        }
    }
}

pub(super) struct WorkingFile {
    pub path: PathBuf,
    pub temporary: bool,
}

impl Drop for WorkingFile {
    fn drop(&mut self) {
        if self.temporary {
            let _ = fs::remove_file(&self.path);
        }
    }
}

pub(super) fn path_exists(path: &Path) -> io::Result<bool> {
    match fs::symlink_metadata(path) {
        Ok(_) => Ok(true),
        Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(false),
        Err(error) => Err(error),
    }
}

pub(super) fn rename_new(source: &Path, target: &Path) -> io::Result<()> {
    let _released = super::panel_watch::release_below(source);
    let source = path_wide(&rename_path(source)?);
    let target = path_wide(&rename_path(target)?);
    if unsafe { MoveFileExW(source.as_ptr(), target.as_ptr(), 0) } == 0 {
        return Err(io::Error::last_os_error());
    }
    Ok(())
}

pub(super) fn rename_checked_for_undo(
    source: &Path, target: &Path, expected: &LocalPathState, expected_parent: &LocalPathState,
) -> io::Result<()> {
    let _released = super::panel_watch::release_below(source);
    let parent = target.parent().ok_or_else(|| io::Error::other("Brak poprzedniego folderu"))?;
    let name = target.file_name().ok_or_else(|| io::Error::other("Brak poprzedniej nazwy"))?;
    let folder = open_undo_parent(parent, expected_parent)?;
    let file = undo_rename_source(source)?;
    if &LocalPathState::read_handle(&file)? != expected {
        return Err(io::Error::other("Przeniesiona pozycja zmieniła się od czasu operacji"));
    }
    rename_undo_handle(&file, &folder, name)
}

fn undo_rename_source(source: &Path) -> io::Result<fs::File> {
    fs::OpenOptions::new().access_mode(DELETE | FILE_READ_ATTRIBUTES)
        .share_mode(FILE_SHARE_READ)
        .custom_flags(FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT).open(source)
}

pub(super) fn rename_undo_handle(file: &fs::File, folder: &fs::File, name: &OsStr) -> io::Result<()> {
    let name = path_wide(&undo_parent_path(folder)?.join(name));
    let offset = std::mem::offset_of!(FILE_RENAME_INFO, FileName);
    let size = (offset + name.len() * size_of::<u16>()).max(size_of::<FILE_RENAME_INFO>());
    let mut buffer = vec![0usize; size.div_ceil(size_of::<usize>())];
    let info = buffer.as_mut_ptr().cast::<FILE_RENAME_INFO>();
    unsafe {
        // The zeroed ReplaceIfExists flag leaves any new occupant untouched.
        (*info).FileNameLength = ((name.len() - 1) * size_of::<u16>()) as u32;
        std::ptr::copy_nonoverlapping(name.as_ptr(), std::ptr::addr_of_mut!((*info).FileName).cast(), name.len());
        if SetFileInformationByHandle(file.as_raw_handle(), FileRenameInfo, info.cast(), size as u32) == 0 {
            return Err(io::Error::last_os_error());
        }
    }
    Ok(())
}

pub(super) fn undo_parent_path(folder: &fs::File) -> io::Result<PathBuf> {
    let mut buffer = vec![0u16; 32_768];
    let length = unsafe { GetFinalPathNameByHandleW(folder.as_raw_handle(), buffer.as_mut_ptr(), buffer.len() as u32, 0) } as usize;
    if length == 0 { return Err(io::Error::last_os_error()); }
    if length >= buffer.len() { return Err(io::Error::other("Ścieżka poprzedniego folderu jest za długa")); }
    Ok(PathBuf::from(OsString::from_wide(&buffer[..length])))
}

pub(super) fn open_undo_parent(path: &Path, expected: &LocalPathState) -> io::Result<fs::File> {
    let folder = fs::OpenOptions::new().access_mode(FILE_READ_ATTRIBUTES)
        .share_mode(FILE_SHARE_READ | FILE_SHARE_WRITE)
        .custom_flags(FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT).open(path)?;
    if expected.same_object(&LocalPathState::read_handle(&folder)?) {
        Ok(folder)
    } else {
        Err(io::Error::other("Poprzedni folder został zastąpiony"))
    }
}

fn rename_path(path: &Path) -> io::Result<Cow<'_, Path>> {
    if path.as_os_str().encode_wide().count() < 260 {
        return Ok(Cow::Borrowed(path));
    }
    let (Some(parent), Some(name)) = (path.parent(), path.file_name()) else {
        return Err(io::Error::other(
            "Nie można określić nazwy i folderu pozycji",
        ));
    };
    // Canonicalize the parent only so the rename acts on the entry itself, including links.
    Ok(Cow::Owned(fs::canonicalize(parent)?.join(name)))
}

pub(super) unsafe fn stage_local_item(
    destination: &Path,
    progress: &mut ProgressReporter,
    copy: impl FnOnce(&Path, &mut ProgressReporter) -> io::Result<OperationResult>,
) -> io::Result<OperationResult> {
    stage_local_item_with_mode(destination, progress, LocalCopyMode::Ask, copy).map(|(result, _)| result)
}

pub(super) enum LocalCopyMode {
    Ask,
    TrackNew,
    TrackCopy,
    VerifyPublication { undoable: bool },
    RequireVacant,
}

pub(super) struct LocalPublication {
    pub(super) path: PathBuf,
    pub(super) state: LocalPathState,
    pub(super) copy: Option<CopySnapshot>,
    pub(super) previous: Option<file_undo::ReplacementBackup>,
}

#[derive(Clone, PartialEq, Eq)]
struct CopyVersion {
    state: LocalPathState,
    change_time: i64,
    attributes: u32,
    streams: Vec<ntfs_streams::NamedStream>,
}

impl CopyVersion {
    fn matches_moved_entry(&self, moved: &Self) -> bool {
        self.state == moved.state && self.attributes == moved.attributes && self.streams == moved.streams
    }

    fn read(file: &fs::File) -> io::Result<Self> {
        let state = LocalPathState::read_handle(file)?;
        let mut info: FILE_BASIC_INFO = unsafe { std::mem::zeroed() };
        if !state.supports_undo()
            || unsafe { GetFileInformationByHandleEx(file.as_raw_handle(), FileBasicInfo,
                (&mut info as *mut FILE_BASIC_INFO).cast(), size_of::<FILE_BASIC_INFO>() as u32) } == 0
            || info.ChangeTime == 0
        {
            return Err(io::Error::other("System plików nie pozwala potwierdzić stanu kopii"));
        }
        let streams = ntfs_streams::inventory(file)?;
        Ok(Self { state, change_time: info.ChangeTime, attributes: info.FileAttributes, streams })
    }
}

#[derive(Clone, PartialEq, Eq)]
pub(super) struct CopySnapshot {
    root: CopyVersion,
    // Undo history keeps many snapshots. A sorted list takes less memory than a map.
    children: Box<[(Box<Path>, CopyVersion)]>,
}

impl CopySnapshot {
    pub(super) fn empty_creation(path: &Path, expected: &LocalPathState, cancel: &AtomicBool) -> io::Result<Self> {
        if cancel.load(Ordering::Relaxed) {
            return Err(io::Error::from(io::ErrorKind::Interrupted));
        }
        let root = CopyVersion::read(&LocalPathState::open_metadata(path)?)?;
        if !root.state.same_object(expected) {
            return Err(io::Error::other("Utworzona pozycja została zmieniona lub zastąpiona"));
        }
        if !root.streams.is_empty() {
            return Err(io::Error::other("Utworzona pozycja zawiera dodatkowe dane"));
        }
        if root.state.is_directory() {
            if fs::read_dir(path)?.next().transpose()?.is_some() {
                return Err(io::Error::other("Utworzony folder nie jest już pusty"));
            }
        } else if root.state.size != [0, 0] {
            return Err(io::Error::other("Utworzony plik nie jest już pusty"));
        }
        Ok(Self { root, children: Box::default() })
    }

    pub(super) fn matches_moved_tree(&self, moved: &Self) -> bool {
        // The Shell can update NTFS change times on descendants when recycling a directory.
        // Check the same identities and data metadata, then use the in-bin snapshot for undo.
        self.root.matches_moved_entry(&moved.root)
            && self.children.len() == moved.children.len()
            && self.children.iter().zip(&moved.children).all(|((path, version), (moved_path, entry))|
                path == moved_path && version.matches_moved_entry(entry))
    }

    pub(super) fn read_path(path: &Path, cancel: &AtomicBool) -> io::Result<Self> {
        Self::capture(path, &LocalPathState::open_metadata(path)?, cancel)
    }

    fn capture(path: &Path, file: &fs::File, cancel: &AtomicBool) -> io::Result<Self> {
        let root = CopyVersion::read(file)?;
        let mut children = HashMap::new();
        if root.state.is_directory() {
            Self::read_children(path, Path::new(""), &mut children, cancel)?;
        }
        let mut children: Box<[_]> = children.into_iter()
            .map(|(path, version)| (path.into_boxed_path(), version)).collect();
        children.sort_unstable_by(|(a, _), (b, _)| a.as_os_str().cmp(b.as_os_str()));
        Ok(Self { root, children })
    }

    fn read_children(folder: &Path, relative: &Path, children: &mut HashMap<PathBuf, CopyVersion>, cancel: &AtomicBool) -> io::Result<()> {
        // Walk paths iteratively. A substituted junction is rejected by CopyVersion before traversal.
        let mut pending = vec![(folder.to_path_buf(), relative.to_path_buf())];
        while let Some((folder, relative)) = pending.pop() {
            for entry in fs::read_dir(folder)? {
                if cancel.load(Ordering::Relaxed) {
                    return Err(io::Error::from(io::ErrorKind::Interrupted));
                }
                let entry = entry?;
                let path = entry.path();
                let key = relative.join(entry.file_name());
                let version = CopyVersion::read(&LocalPathState::open_metadata(&path)?)?;
                if version.state.is_directory() {
                    pending.push((path, key.clone()));
                }
                children.insert(key, version);
            }
        }
        Ok(())
    }

    fn update_root_after_rename(&mut self, file: &fs::File) -> io::Result<()> {
        let renamed = CopyVersion::read(file)?;
        if !renamed.state.same_volume(&self.root.state) || renamed.state.file_index != self.root.state.file_index
            || renamed.state.kind != self.root.state.kind || renamed.state.size != self.root.state.size
            || renamed.state.write_time != self.root.state.write_time || renamed.attributes != self.root.attributes
            || renamed.streams != self.root.streams
        {
            return Err(io::Error::other("Pozycja została zmieniona podczas zapisywania"));
        }
        self.root = renamed;
        Ok(())
    }

    pub(super) fn verify(&self, path: &Path, cancel: &AtomicBool) -> io::Result<()> {
        let file = LocalPathState::open_metadata(path)?;
        if Self::capture(path, &file, cancel)? == *self {
            Ok(())
        } else {
            Err(copy_changed(path))
        }
    }

    fn lock_child_stream_writes(&self, path: &Path, cancel: &AtomicBool) -> io::Result<Vec<fs::File>> {
        let mut handles = Vec::new();
        for (relative, version) in &self.children {
            if !version.streams.is_empty() {
                ntfs_streams::lock_writes(&path.join(relative), &version.streams, cancel, &mut handles)?;
            }
        }
        Ok(handles)
    }
}

fn copy_changed(path: &Path) -> io::Error {
    io::Error::other(format!("Kopia „{}” została zmieniona lub zastąpiona", display_name(path)))
}

fn recycle_shell_path(path: &Path, expected: &CopyVersion) -> io::Result<PathBuf> {
    let local = matches!(path.components().next(), Some(std::path::Component::Prefix(prefix))
        if matches!(prefix.kind(), std::path::Prefix::VerbatimDisk(_)));
    let candidate = if local {
        // Shell parsing expects a DOS path for a local drive. Check the identity again
        // because removing the prefix can change how a name is interpreted by Windows.
        let name: Vec<_> = path.as_os_str().encode_wide().skip(4).collect();
        PathBuf::from(OsString::from_wide(&name))
    } else {
        path.to_path_buf()
    };
    if CopyVersion::read(&LocalPathState::open_metadata(&candidate)?)? != *expected {
        return Err(copy_changed(path));
    }
    Ok(candidate)
}

pub(super) fn recycle_unchanged_copy(
    path: &Path, parent: &LocalPathState, snapshot: &mut CopySnapshot, cancel: &AtomicBool,
    verify_contents: impl Fn(&Path) -> io::Result<()>,
) -> io::Result<()> {
    let _released = super::panel_watch::release_below(path);
    let original_name = path.file_name().ok_or_else(|| io::Error::other("Brak nazwy kopii"))?;
    let original_parent = open_undo_parent(path.parent().ok_or_else(|| io::Error::other("Brak folderu kopii"))?, parent)?;
    let root = undo_rename_source(path)?;
    let mut root_streams = Vec::new();
    ntfs_streams::lock_writes(path, &snapshot.root.streams, cancel, &mut root_streams)?;
    let bin = recycle_bin::RecycleBin::open()?;
    let mut stage = LocalStage::new(path)?;
    stage.retain_previous = true;
    let result = (|| {
        let stage_parent = open_undo_parent(&stage.directory, &LocalPathState::read(&stage.directory)?)?;
        let staged = stage.directory.join(original_name);
        if cancel.load(Ordering::Relaxed) {
            return Err(io::Error::from(io::ErrorKind::Interrupted));
        }
        {
            // Windows denies directory renames with open descendants, even with delete sharing.
            let _children = snapshot.lock_child_stream_writes(path, cancel)?;
            if CopySnapshot::capture(path, &root, cancel)? != *snapshot {
                return Err(copy_changed(path));
            }
            verify_contents(path)?;
        }
        rename_undo_handle(&root, &stage_parent, original_name)?;
        let result = snapshot.update_root_after_rename(&root).and_then(|()| {
            let _children = snapshot.lock_child_stream_writes(&staged, cancel)?;
            if CopySnapshot::capture(&staged, &root, cancel)? != *snapshot {
                return Err(copy_changed(path));
            }
            verify_contents(&staged)?;
            if cancel.load(Ordering::Relaxed) {
                return Err(io::Error::from(io::ErrorKind::Interrupted));
            }
            Ok(())
        });
        let (error, moving_file) = match result {
            Ok(()) => {
                drop(root);
                match recycle_shell_path(&staged, &snapshot.root).and_then(|path| bin.recycle(&path)) {
                    Ok(()) => return Ok(()),
                    Err(error) => (error, undo_rename_source(&staged)),
                }
            }
            Err(error) => (error, Ok(root)),
        };
        let rollback = moving_file.and_then(|file| {
            if !snapshot.root.state.same_object(&LocalPathState::read_handle(&file)?) {
                return Err(copy_changed(path));
            }
            rename_undo_handle(&file, &original_parent, original_name)?;
            snapshot.update_root_after_rename(&file)
        });
        match rollback {
            Ok(()) => Err(error),
            Err(restore) => Err(io::Error::other(format!("{error}. Sprawdź kopię w {}. {restore}", staged.display()))),
        }
    })();
    // This directory may contain a copy that could not be returned. Remove it only when empty.
    stage.clean_up(true);
    result
}

pub(super) unsafe fn stage_local_item_with_mode(
    destination: &Path,
    progress: &mut ProgressReporter,
    mode: LocalCopyMode,
    copy: impl FnOnce(&Path, &mut ProgressReporter) -> io::Result<OperationResult>,
) -> io::Result<(OperationResult, Option<LocalPublication>)> {
    stage_from_source(None, destination, progress, mode, copy)
}

pub(super) unsafe fn stage_from_source(
    source: Option<&Path>,
    destination: &Path,
    progress: &mut ProgressReporter,
    mode: LocalCopyMode,
    copy: impl FnOnce(&Path, &mut ProgressReporter) -> io::Result<OperationResult>,
) -> io::Result<(OperationResult, Option<LocalPublication>)> {
    if progress.is_canceled() {
        return Ok((OperationResult::Canceled, None));
    }
    let mut keep_both = false;
    let mut previous = None;
    let mut cloud_replace = false;
    let replace = if path_exists(destination)? {
        if matches!(mode, LocalCopyMode::RequireVacant) {
            return Err(io::Error::new(io::ErrorKind::AlreadyExists, "Poprzednia nazwa jest już zajęta"));
        }
        let current = LocalPathState::read(destination);
        // Also a link to a folder. Only joining folders may change what is inside one.
        let folder = current.as_ref().is_ok_and(LocalPathState::is_directory);
        let backup = if !folder && matches!(mode, LocalCopyMode::TrackCopy | LocalCopyMode::TrackNew | LocalCopyMode::VerifyPublication { .. })
            && current.as_ref().is_ok_and(LocalPathState::supports_undo)
            && recycle_bin::available(&[destination.to_path_buf()])
        {
            file_undo::Origin::capture(destination, ItemCounts::default())
        } else {
            None
        };
        let cloud = match &current {
            Ok(state) => cloud_move::cloud_file(destination, state)?,
            Err(_) => false,
        };
        let notice = match (&backup, &mode) {
            _ if folder => ConflictBackup::Folder,
            (None, _) if cloud => ConflictBackup::Cloud,
            (None, _) => ConflictBackup::Permanent,
            (Some(_), LocalCopyMode::VerifyPublication { undoable: false }) => ConflictBackup::Recycled,
            (Some(_), _) if progress.undo_unavailable => ConflictBackup::Recycled,
            (Some(_), _) => ConflictBackup::Undoable,
        };
        match progress.ask_local_conflict(destination, notice)? {
            ConflictChoice::Merge => return Err(transfer_merge::unexpected_conflict_choice()),
            ConflictChoice::Replace if folder => return Err(transfer_merge::unexpected_conflict_choice()),
            ConflictChoice::Replace => {
                previous = backup;
                cloud_replace = cloud;
                Some(current?)
            }
            ConflictChoice::KeepBoth => {
                keep_both = true;
                None
            }
            ConflictChoice::Skip => return Ok((OperationResult::Skipped, None)),
            ConflictChoice::Cancel => return Ok((OperationResult::Canceled, None)),
        }
    } else {
        None
    };
    let parent = destination.parent().ok_or_else(|| io::Error::other("Brak folderu docelowego"))?;
    let cloud = source.is_some() && replace.is_none()
        && cloud_staging::cloud_parent(&progress.transfer_roots, parent);
    let anchor = if cloud { Some(LocalPathState::read(parent)?) } else { None };
    // Do not change staging for replacements, undo, archive extraction or
    // remote sources. Never stage a new directory inside a sync root.
    let tree = source.zip(anchor.as_ref()).filter(|(src, _)| fs::symlink_metadata(src).is_ok_and(|m| m.is_dir()));
    let mut stage = if let Some((src, dir)) = tree {
        let Some(stage) = cloud_staging::prepare(src, destination, &progress.transfer_roots, dir) else {
            return cloud_tree::publish(src, destination, dir, keep_both, progress)
                .inspect_err(|_| progress.replacement_requires_bin = true);
        };
        stage
    } else {
        LocalStage::new(destination)?
    };
    // Without access to the folder nothing was started, so administrator rights can still help.
    progress.replacement_requires_bin |= cloud_replace || previous.is_some();
    let mut denied = false;
    let mut publication = None;
    let mut publish_error = |error: io::Error| {
        denied = tree.is_some() && (error.raw_os_error() == Some(5) || cloud_move::is_busy(&error));
        cloud_staging::publication_error(error, cloud)
    };
    let result = progress.publish_copy(|progress| {
        let result = copy(&stage.payload(), progress)?;
        if result != OperationResult::Done {
            return Ok(result);
        }
        if progress.is_canceled() {
            return Ok(OperationResult::Canceled);
        }
        progress.update("Zapisywanie pozycji w miejscu docelowym.", None, Some(destination));
        let tracked_replacement = previous.is_some();
        let verify = matches!(mode, LocalCopyMode::VerifyPublication { .. });
        let track_snapshot = tracked_replacement || verify || matches!(mode, LocalCopyMode::TrackCopy);
        let payload = if (!tracked_replacement && replace.is_some() && !verify) || matches!(mode, LocalCopyMode::Ask) {
            None
        } else if track_snapshot {
            // Hold the staged root against writes, while allowing its publication by rename.
            fs::OpenOptions::new().access_mode(FILE_READ_ATTRIBUTES).share_mode(FILE_SHARE_READ | FILE_SHARE_DELETE)
                .custom_flags(FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT).open(stage.payload()).ok()
        } else {
            LocalPathState::open_metadata(&stage.payload()).ok()
        };
        let copy = payload.as_ref().filter(|_| track_snapshot)
            .and_then(|file| CopySnapshot::capture(&stage.payload(), file, &progress.cancel_flag).ok());
        if progress.is_canceled() {
            return Ok(OperationResult::Canceled);
        }
        if verify && copy.is_none() {
            return Err(io::Error::other("Nie można sprawdzić przygotowanej kopii w miejscu docelowym"));
        }
        let mut recycled = None;
        if let Some(expected) = &anchor {
            cloud_staging::check_parent(parent, expected)?;
            cloud_move::check_destination(destination)?;
        }
        let saved = if keep_both {
            let Some(alternative) = numbered_copy(&stage.payload(), destination, || progress.is_canceled())
                .map_err(&mut publish_error)? else {
                return Ok(OperationResult::Canceled);
            };
            progress.record_numbered_copy(&alternative);
            alternative
        } else if let (Some(original), Some(expected)) = (previous, replace.as_ref()) {
            if copy.is_none() {
                return Err(io::Error::other("Nie można sprawdzić nowej wersji. Wybierz Zachowaj obie wersje."));
            }
            recycled = Some(stage.commit_replacement(destination, original, expected, &progress.cancel_flag)
                .inspect_err(|error| progress.note_busy_target(error, destination))?);
            destination.to_path_buf()
        } else if cloud_replace {
            // The staged copy is complete. Protect the old cloud item just as
            // for a same-tree move, including copies into the provider.
            drop(payload);
            let staged = stage.payload();
            let incoming = LocalPathState::read(&staged)?;
            let old = replace.as_ref().ok_or_else(|| io::Error::other("Brak poprzedniej wersji pliku"))?;
            cloud_move::replace(&staged, destination, &incoming, old, progress)?;
            return Ok(OperationResult::Done);
        } else {
            if replace.is_none() {
                directory_publish::publish(&stage.payload(), destination, || progress.is_canceled())
                    .map_err(&mut publish_error)?;
            } else {
                stage.commit(destination, replace).inspect_err(|error| progress.note_busy_target(error, destination))?;
            }
            destination.to_path_buf()
        };
        // The filesystem can update the metadata on rename. Read it on the same
        // handle after publication, even if another process replaces the path.
        publication = payload.and_then(|file| {
            let state = LocalPathState::read_handle(&file).ok()?;
            let copy = copy.and_then(|mut snapshot| snapshot.update_root_after_rename(&file).ok().map(|()| snapshot));
            Some(LocalPublication { path: saved, state, copy, previous: recycled })
        });
        Ok(OperationResult::Done)
    });
    if denied && let Some((_, dir)) = tree {
        // Only a failed no-replace publication can enter this branch. Reuse
        // the complete private copy, recheck the parent and reserve anew.
        return cloud_tree::publish(&stage.payload(), destination, dir, keep_both, progress)
            .inspect_err(|_| progress.replacement_requires_bin = true);
    }
    Ok((result?, publication))
}

/// Replaces only a file and only after an explicit choice. Otherwise a taken name is an error.
pub(super) fn stage_elevated_item(
    destination: &Path,
    choice: elevated_transfer::Choice,
    expected: Option<&LocalPathState>,
    copy: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<PathBuf> {
    use elevated_transfer::Choice;
    let occupied = path_exists(destination)?;
    let replace = match choice {
        Choice::Replace if occupied => {
            let state = LocalPathState::read(destination)?;
            if !state.is_directory() && Some(&state) != expected {
                return Err(io::Error::new(io::ErrorKind::AlreadyExists,
                    "Pozycja docelowa zmieniła się od czasu potwierdzenia i pozostała bez zmian."));
            }
            Some(state).filter(|state| !state.is_directory())
        }
        _ => None,
    };
    if occupied && replace.is_none() && !matches!(choice, Choice::KeepBoth) {
        return Err(name_taken());
    }
    let mut stage = LocalStage::new(destination)?;
    copy(&stage.payload())?;
    match stage.commit(destination, replace) {
        Err(_) if matches!(choice, Choice::KeepBoth) && path_exists(destination)? => {
            numbered_copy(&stage.payload(), destination, || false)?.ok_or_else(name_taken)
        }
        Err(_) if !matches!(choice, Choice::Replace) && path_exists(destination)? => Err(name_taken()),
        result => result.map(|()| destination.to_path_buf()),
    }
}

fn name_taken() -> io::Error {
    io::Error::new(io::ErrorKind::AlreadyExists, "Nazwa w folderze docelowym jest już zajęta. Istniejąca pozycja pozostała bez zmian.")
}

pub(super) fn stage_local_file(
    destination: &Path,
    replace: Option<LocalPathState>,
    write: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<()> {
    if replace.is_none() && path_exists(destination)? {
        return Err(io::Error::new(
            io::ErrorKind::AlreadyExists,
            "Plik wynikowy już istnieje. Wybierz inną nazwę.",
        ));
    }
    let mut stage = LocalStage::new(destination)?;
    write(&stage.payload())?;
    stage.commit(destination, replace)
}

pub(super) fn stage_existing_local_file(
    destination: &Path,
    expected: &LocalPathState,
    write: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<()> {
    let mut stage = LocalStage::new(destination)?;
    write(&stage.payload())?;
    stage.replace_existing(destination, expected)
}

pub(super) struct ArchiveBackup(LocalStage);

impl ArchiveBackup {
    pub(super) fn path(&self) -> PathBuf { self.0.directory.join("previous") }

    pub(super) fn restore(&self, destination: &Path, expected: &LocalPathState, saved: &LocalPathState) -> io::Result<Self> {
        let parent = LocalPathState::read(destination.parent().unwrap())?;
        let mut stage = LocalStage::new(destination)?;
        stage.replace_existing_with(destination, expected, || {
            rename_checked_for_undo(&self.path(), destination, saved, &parent)
        })?;
        Ok(Self(stage))
    }
}

pub(super) fn stage_undoable_archive(
    destination: &Path, expected: &LocalPathState, write: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<ArchiveBackup> {
    let mut stage = LocalStage::new(destination)?;
    hide_stage(&stage);
    write(&stage.payload())?;
    stage.replace_existing(destination, expected)?;
    Ok(ArchiveBackup(stage))
}

fn hide_stage(stage: &LocalStage) {
    use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_HIDDEN, SetFileAttributesW};
    unsafe { SetFileAttributesW(path_wide(&stage.directory).as_ptr(), FILE_ATTRIBUTE_HIDDEN); }
}

pub(super) struct HeldArchiveSource {
    pub(super) path: PathBuf,
    stage: LocalStage,
    parent: LocalPathState,
    saved: CopySnapshot,
}

impl HeldArchiveSource {
    pub(super) fn saved_path(&self) -> PathBuf { self.stage.payload() }

    pub(super) fn validate(&self, cancel: &AtomicBool) -> io::Result<()> {
        let path = &self.path;
        if !LocalPathState::read(path.parent().unwrap())?.same_object(&self.parent) {
            return Err(io::Error::other("Poprzedni folder został zastąpiony"));
        }
        if path_exists(path)? {
            return Err(io::Error::new(io::ErrorKind::AlreadyExists,
                format!("Poprzednia nazwa „{}” jest już zajęta", display_name(path))));
        }
        self.saved.verify(&self.saved_path(), cancel)
    }

    pub(super) fn restore(&self) -> io::Result<()> {
        rename_checked_for_undo(&self.saved_path(), &self.path, &self.saved.root.state, &self.parent)
    }
}

pub(super) fn hold_archive_source(
    path: &Path, expected: &CopySnapshot, cancel: &AtomicBool, verify_contents: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<HeldArchiveSource> {
    let parent = LocalPathState::read(path.parent().unwrap())?;
    let mut stage = LocalStage::new(path)?;
    hide_stage(&stage);
    let stage_parent = LocalPathState::read(&stage.directory)?;
    let payload = stage.payload();
    expected.verify(path, cancel)?;
    check_summary_canceled(cancel)?;
    rename_checked_for_undo(path, &payload, &expected.root.state, &stage_parent)?;
    stage.retain_previous = true;
    let result = (|| {
        let saved = CopySnapshot::read_path(&payload, cancel)?;
        if !expected.matches_moved_tree(&saved) {
            return Err(copy_changed(path));
        }
        verify_contents(&payload)?;
        Ok(saved)
    })();
    match result {
        Ok(saved) => {
            stage.retain_previous = false;
            Ok(HeldArchiveSource { path: path.to_path_buf(), stage, parent, saved })
        }
        Err(error) => {
            let rollback = LocalPathState::read(&payload).and_then(|state| {
                if !state.same_object(&expected.root.state) {
                    return Err(copy_changed(path));
                }
                rename_checked_for_undo(&payload, path, &state, &parent)
            });
            match rollback {
                Ok(()) => { stage.retain_previous = false; Err(error) }
                Err(restore) => Err(io::Error::other(format!("{error}. Źródło pozostawiono w {}. {restore}", payload.display()))),
            }
        }
    }
}

// Only a positive volume capability query may enable the loss-of-mark prompt.
pub(super) fn lacks_streams(directory: &Path) -> bool {
    use windows_sys::Win32::Storage::FileSystem::{GetVolumeInformationW, GetVolumePathNameW};
    const FILE_NAMED_STREAMS: u32 = 0x40000;
    let mut root = vec![0u16; 32768];
    let mut flags = 0;
    unsafe {
        GetVolumePathNameW(path_wide(directory).as_ptr(), root.as_mut_ptr(), root.len() as u32) != 0
            && GetVolumeInformationW(root.as_ptr(), null_mut(), 0, null_mut(), null_mut(), &mut flags, null_mut(), 0) != 0
            && flags & FILE_NAMED_STREAMS == 0
    }
}

pub(super) fn copy_staged_file(source: &Path, target: &Path, cancel: &AtomicBool) -> io::Result<()> {
    copy_native_file(source, target, cancel, 0)
}

fn copy_native_file(source: &Path, target: &Path, cancel: &AtomicBool, flags: u32) -> io::Result<()> {
    crate::transfer_wait::interruptible(cancel, || copy_native_data(source, target, cancel, flags))
}

fn copy_native_data(source: &Path, target: &Path, cancel: &AtomicBool, flags: u32) -> io::Result<()> {
    use std::ffi::c_void;
    use windows_sys::Win32::Foundation::HANDLE;

    unsafe extern "system" fn copy_progress(
        _: i64,
        _: i64,
        _: i64,
        _: i64,
        _: u32,
        _: u32,
        _: HANDLE,
        _: HANDLE,
        data: *const c_void,
    ) -> u32 {
        // The flag remains valid for the duration of the synchronous CopyFileExW call.
        if unsafe { &*data.cast::<AtomicBool>() }.load(Ordering::Relaxed) {
            PROGRESS_CANCEL
        } else {
            PROGRESS_CONTINUE
        }
    }

    let input = fs::File::open(source)?;
    let streams = ntfs_streams::Snapshot::capture(&input)?;
    let source = path_wide(&rename_path(source)?);
    let target_path = path_wide(&rename_path(target)?);
    let copied = unsafe {
        CopyFileExW(
            source.as_ptr(),
            target_path.as_ptr(),
            Some(copy_progress),
            (cancel as *const AtomicBool).cast(),
            null_mut(),
            flags,
        )
    };
    if cancel.load(Ordering::Relaxed) {
        Err(io::ErrorKind::Interrupted.into())
    } else if copied == 0 {
        Err(io::Error::last_os_error())
    } else {
        streams.verify_native_copy(&input, &fs::File::open(target)?)
    }
}

pub(super) fn copy_directory_streams(source: &Path, target: &Path, cancel: Option<&AtomicBool>) -> io::Result<()> {
    let input = LocalPathState::open_metadata(source)?;
    ntfs_streams::Snapshot::capture(&input)?.copy_to(source, &input, target, cancel)
}

#[derive(Clone, Copy, Default)]
pub(super) struct ExtractionTally {
    pub saved: usize,
    pub skipped: usize,
}

pub(super) fn with_archive_extraction_stage<T>(
    destination: &Path,
    work: impl FnOnce(&Path, &Path) -> io::Result<T>,
) -> io::Result<T> {
    let stage = LocalStage::new(&destination.join("_staged_extraction"))?;
    let payload = stage.payload();
    fs::create_dir(&payload)?;
    work(&payload, &stage.directory)
}

pub(super) unsafe fn extract_to_stage(
    destination: &Path,
    progress: &mut ProgressReporter,
    tally: &mut ExtractionTally,
    extract: impl FnOnce(&Path, &mut ProgressReporter) -> io::Result<()>,
) -> io::Result<()> {
    let destination_exists = path_exists(destination)?;
    let stage = if destination_exists {
        LocalStage::new(&destination.join("_staged_extraction"))?
    } else {
        LocalStage::new(destination)?
    };
    let payload = stage.payload();
    fs::create_dir(&payload)?;
    extract(&payload, progress)?;
    validate_extracted_tree(&payload, progress)?;
    check_extraction_canceled(progress)?;
    if destination_exists {
        publish_extracted(&payload, destination, progress, tally)
    } else {
        rename_new(&payload, destination)?;
        tally.saved += 1;
        Ok(())
    }
}

fn check_extraction_canceled(progress: &ProgressReporter) -> io::Result<()> {
    if progress.is_canceled() {
        return Err(io::Error::new(
            io::ErrorKind::Interrupted,
            "Anulowano wypakowywanie",
        ));
    }
    Ok(())
}

fn validate_extracted_tree(directory: &Path, progress: &ProgressReporter) -> io::Result<()> {
    for entry in fs::read_dir(directory)? {
        check_extraction_canceled(progress)?;
        let entry = entry?;
        let metadata = fs::symlink_metadata(entry.path())?;
        if metadata.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 {
            return Err(io::Error::other(
                "Archiwum zawiera dowiązanie. Wypakowywanie tej pozycji jest niedostępne.",
            ));
        }
        if metadata.is_dir() {
            validate_extracted_tree(&entry.path(), progress)?;
        }
    }
    Ok(())
}

unsafe fn publish_extracted(
    source: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
    tally: &mut ExtractionTally,
) -> io::Result<()> {
    for entry in fs::read_dir(source)? {
        check_extraction_canceled(progress)?;
        let entry = entry?;
        let name = entry.file_name();
        let staged = source.join(&name);
        let target = destination.join(&name);
        if !path_exists(&target)? {
            rename_new(&staged, &target)?;
            tally.saved += 1;
        } else if entry.file_type()?.is_dir()
            && fs::symlink_metadata(&target).is_ok_and(|metadata| {
                metadata.is_dir() && metadata.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT == 0
            })
        {
            publish_extracted(&staged, &target, progress, tally)?;
        } else {
            match stage_local_item(&target, progress, |temporary, _| {
                rename_new(&staged, temporary)?;
                Ok(OperationResult::Done)
            })? {
                OperationResult::Done => tally.saved += 1,
                OperationResult::Skipped => tally.skipped += 1,
                OperationResult::Canceled => {
                    return Err(io::Error::new(
                        io::ErrorKind::Interrupted,
                        "Anulowano wypakowywanie",
                    ));
                }
            }
        }
    }
    Ok(())
}

fn same_path(left: &Path, right: &Path) -> bool {
    left == right || left.to_string_lossy().to_lowercase() == right.to_string_lossy().to_lowercase()
}

pub(super) fn validate_local_destination(source: &Path, directory: &Path) -> Result<(), String> {
    let name = source
        .file_name()
        .ok_or_else(|| "Nie można określić nazwy źródła".to_string())?;
    let destination = directory.join(name);
    if same_path(source, &destination) {
        return Err("Źródło i cel są takie same".to_string());
    }
    let source_path =
        fs::canonicalize(source).map_err(|error| format!("Nie można sprawdzić źródła. {error}"))?;
    if fs::canonicalize(&destination).is_ok_and(|path| same_path(&source_path, &path)) {
        return Err("Źródło i cel wskazują tę samą pozycję".to_string());
    }
    let directory = fs::canonicalize(directory)
        .map_err(|error| format!("Nie można sprawdzić folderu docelowego. {error}"))?;
    if source.is_dir()
        && directory
            .ancestors()
            .any(|parent| same_path(parent, &source_path))
    {
        return Err("Nie można kopiować lub przenosić katalogu do jego wnętrza".to_string());
    }
    Ok(())
}

pub(super) fn local_child(directory: &Path, name: &str) -> io::Result<PathBuf> {
    super::file_apps::validate_filename(name).map_err(io::Error::other)?;
    Ok(directory.join(name))
}

#[derive(PartialEq, Eq)]
struct RemoteState {
    size: u64,
    modified: Option<SystemTime>,
    is_dir: bool,
}

impl RemoteState {
    fn new(file: &RemoteFile) -> Self {
        Self { size: file.metadata().size, modified: file.metadata().modified, is_dir: file.is_dir() }
    }

    /// The date of a file left out of the FTP listing is not known.
    fn is_same_version(&self, other: &Self) -> bool {
        self.size == other.size && self.is_dir == other.is_dir
            && (self.modified == other.modified || self.modified.is_none())
    }

    fn version(&self) -> String {
        cloud_move::version("Na serwerze", self.is_dir, self.size, self.modified.and_then(format_system_time_label))
    }
}

pub(super) fn remote_version(title: &str, file: &RemoteFile) -> String {
    let metadata = file.metadata();
    cloud_move::version(title, file.is_dir(), metadata.size, metadata.modified.and_then(format_system_time_label))
}

fn remote_state(client: &mut RemoteClient, path: &Path) -> io::Result<RemoteState> {
    client.stat_for_tree(path).map(|file| RemoteState::new(&file))
}

/// Reads what is under the target name. The listing of a joined folder is enough for a taken
/// name, because an outdated answer is found out before anything is replaced.
fn remote_target(client: &mut RemoteClient, destination: &Path, progress: &ProgressReporter) -> io::Result<Option<RemoteState>> {
    let taken = match progress.connections.listings.target_entry(destination) {
        Some(Some(entry)) if matches!(client, RemoteClient::Ftp(_) | RemoteClient::Sftp(_)) =>
            return Ok(Some(RemoteState::new(entry))),
        Some(_) => ftp_lookup::is_taken(client, destination)?,
        None => client.exists(destination)?,
    };
    if taken { remote_state(client, destination).map(Some) } else { Ok(None) }
}

#[derive(PartialEq, Eq)]
pub(super) struct RemoteMoveSource {
    metadata: RemoteMetadata,
    children: Option<BTreeMap<String, RemoteMoveSource>>,
    /// Read for a single file, without the listing of its folder.
    direct: bool,
}

#[derive(PartialEq, Eq)]
enum MoveSourceState {
    Local(HashMap<PathBuf, LocalMoveVersion>),
    Remote(RemoteMoveSource),
    Sudo(sftp_sudo_transfer::SourceTree),
}

#[derive(PartialEq, Eq)]
pub(super) struct MoveSourceSnapshot(MoveSourceState);

impl MoveSourceSnapshot {
    pub(super) fn capture(remote: Option<&RemoteLocation>, path: &Path) -> io::Result<Self> {
        if let Some(remote) = remote {
            Self::capture_remote(remote, path, &mut RemoteConnections::default(), &Arc::default())
        } else {
            let mut entries = HashMap::new();
            read_local_move_source(path, Path::new(""), &mut entries)?;
            Ok(Self(MoveSourceState::Local(entries)))
        }
    }

    pub(super) fn capture_remote(
        remote: &RemoteLocation,
        path: &Path,
        connections: &mut RemoteConnections,
        cancel: &Arc<AtomicBool>,
    ) -> io::Result<Self> {
        let source = if remote.uses_sftp_sudo() {
            sftp_sudo_transfer::capture_source_tree(remote, path, cancel).map(MoveSourceState::Sudo)
        } else {
            RemoteMoveSource::capture(remote, path, connections, cancel).map(MoveSourceState::Remote)
        };
        let source = source.map_err(|error| {
            if remote.resource.protocol == NetworkProtocol::Sftp {
                io::Error::new(error.kind(), format!("źródło SFTP: {error}"))
            } else {
                error
            }
        })?;
        Ok(Self(source))
    }

    pub(super) fn sudo_tree(&self) -> Option<&sftp_sudo_transfer::SourceTree> {
        match &self.0 {
            MoveSourceState::Sudo(tree) => Some(tree),
            _ => None,
        }
    }

    pub(super) fn remove_remote_after_copy(
        &self,
        client: &mut RemoteClient,
        source: &Path,
        progress: &mut ProgressReporter,
    ) -> io::Result<()> {
        match &self.0 {
            MoveSourceState::Remote(expected) => expected.remove_after_copy(client, source, progress),
            _ => Err(io::Error::other("Brak stanu źródła sieciowego do sprawdzenia.")),
        }
    }

    pub(super) fn has_streams(&self) -> bool {
        matches!(&self.0, MoveSourceState::Local(entries) if entries.values().any(|entry| !entry.streams.is_empty()))
    }

    pub(super) fn can_copy_for_undo(&self) -> bool {
        matches!(&self.0, MoveSourceState::Local(entries) if entries.values().all(|entry| entry.state.supports_undo()))
    }
}

pub(super) fn remove_local_move_source(
    path: &Path,
    before: &MoveSourceSnapshot,
    cancel: &AtomicBool,
    changed_message: &str,
) -> io::Result<()> {
    let changed = || io::Error::other(changed_message.to_owned());
    let check_cancel = || {
        if cancel.load(Ordering::Relaxed) {
            Err(io::Error::from(io::ErrorKind::Interrupted))
        } else {
            Ok(())
        }
    };
    check_cancel()?;
    if &MoveSourceSnapshot::capture(None, path)? != before {
        return Err(changed());
    }
    check_cancel()?;

    let mut stage = LocalStage::new(path)?;
    let staged = stage.payload();
    rename_new(path, &staged)?;
    stage.retain_previous = true;
    let result = MoveSourceSnapshot::capture(None, &staged).and_then(|current| {
        check_cancel()?;
        if &current == before {
            delete_path_after_move(&staged)
        } else {
            Err(changed())
        }
    });
    if let Err(error) = result {
        rename_new(&staged, path).map_err(|restore| io::Error::other(format!(
            "{error}. Źródło pozostawiono w {}. Nie można przywrócić nazwy: {restore}",
            staged.display(),
        )))?;
        stage.retain_previous = false;
        return Err(error);
    }
    stage.retain_previous = false;
    Ok(())
}

#[derive(PartialEq, Eq)]
struct LocalMoveVersion {
    state: LocalPathState,
    streams: Vec<ntfs_streams::NamedStream>,
}

fn read_local_move_source(
    path: &Path,
    relative: &Path,
    entries: &mut HashMap<PathBuf, LocalMoveVersion>,
) -> io::Result<()> {
    let file = LocalPathState::open_metadata(path)?;
    let state = LocalPathState::read_handle(&file)?;
    // Cloud folders are not link targets. Include their contents when a move
    // between volumes has to verify a tree before removing the source.
    let cloud = state.kind & FILE_ATTRIBUTE_REPARSE_POINT != 0 && cloud_move::cloud_handle(&file)?;
    let recurse = state.kind == FILE_ATTRIBUTE_DIRECTORY || (cloud && state.is_directory());
    let streams = if state.supports_undo() || cloud { ntfs_streams::inventory(&file)? } else { Vec::new() };
    entries.insert(relative.to_path_buf(), LocalMoveVersion { state, streams });
    if recurse {
        for child in fs::read_dir(path)? {
            let child = child?;
            read_local_move_source(&child.path(), &relative.join(child.file_name()), entries)?;
        }
    }
    Ok(())
}

impl RemoteMoveSource {
    pub(super) fn capture(
        remote: &RemoteLocation,
        path: &Path,
        connections: &mut RemoteConnections,
        cancel: &AtomicBool,
    ) -> io::Result<Self> {
        let mut client = connections.take(&remote.resource)?;
        // Only the listing can tell a file from a link to it.
        let listed_file = connections.listings.source_entry(path).is_some_and(|entry| entry.is_file() && !entry.is_symlink());
        let result = match listed_file.then(|| Self::read_direct(&mut client, path)).transpose() {
            Ok(Some(Some(file))) => Ok(file),
            Ok(_) => Self::read(&mut client, path, cancel),
            Err(error) => Err(error),
        };
        connections.give_back(&remote.resource, client, result.is_ok());
        result
    }

    fn read_direct(client: &mut RemoteClient, path: &Path) -> io::Result<Option<Self>> {
        Ok(ftp_lookup::file_version(client, path)?.map(|mut metadata| {
            metadata.accessed = None;
            Self { metadata, children: None, direct: true }
        }))
    }

    fn read(client: &mut RemoteClient, path: &Path, cancel: &AtomicBool) -> io::Result<Self> {
        let entry = client.stat_for_tree(path)?;
        Self::read_entry(client, path, entry, cancel)
    }

    fn read_entry(client: &mut RemoteClient, path: &Path, entry: RemoteFile, cancel: &AtomicBool) -> io::Result<Self> {
        if entry.is_symlink() {
            return Err(remote_move_link(path));
        }
        let mut tree = Self { metadata: move_metadata(&entry), children: None, direct: false };
        if !entry.is_dir() {
            return Ok(tree);
        }
        let mut children = BTreeMap::new();
        ensure_not_canceled(cancel)?;
        for child in client.list_dir(path)? {
            let name = child.name();
            if name == "." || name == ".." {
                continue;
            }
            if name.is_empty() || name.contains(['/', '\\']) || children.contains_key(&name) {
                return Err(io::Error::other("Serwer podał nieprawidłową ścieżkę w folderze źródłowym."));
            }
            let child_path = remote_child_path(path, &name);
            // FTP stat would read this same listing again for each child.
            let entry = if matches!(client, RemoteClient::Sftp(_) | RemoteClient::Ftp(_)) || child.is_symlink() {
                child
            } else {
                client.stat(&child_path)?
            };
            children.insert(name, Self::read_entry(client, &child_path, entry, cancel)?);
        }
        tree.children = Some(children);
        Ok(tree)
    }

    fn verify(&self, client: &mut RemoteClient, path: &Path) -> io::Result<()> {
        let current = if self.direct { Self::read_direct(client, path)? } else { Some(Self::read(client, path, &AtomicBool::new(false))?) };
        if current.as_ref() != Some(self) {
            return Err(remote_source_changed());
        }
        Ok(())
    }

    fn remove_after_copy(
        &self,
        client: &mut RemoteClient,
        source: &Path,
        progress: &mut ProgressReporter,
    ) -> io::Result<()> {
        check_remote_move_cancel(progress)?;
        self.verify(client, source)?;
        check_remote_move_cancel(progress)?;
        if self.children.is_none() {
            return client.remove_file(source);
        }

        // Check the folder again under a fresh name before deleting any child.
        // Another application can still create a new folder at the original path.
        let staged = remote_staging_path(source)?;
        if let Err(error) = publish_remote_item(client, source, &staged) {
            if !remote_staging_path_exists(client, &staged).is_ok_and(|exists| !exists) {
                progress.record_remote_staging_path(&staged);
            }
            return Err(error);
        }
        let removed = self.verify(client, &staged)
            .and_then(|()| self.remove_verified_tree(client, &staged, progress));
        if let Err(error) = removed {
            if publish_remote_item(client, &staged, source).is_err() {
                progress.record_remote_staging_path(&staged);
            }
            return Err(error);
        }
        Ok(())
    }

    fn remove_verified_tree(
        &self,
        client: &mut RemoteClient,
        path: &Path,
        progress: &ProgressReporter,
    ) -> io::Result<()> {
        check_remote_move_cancel(progress)?;
        let entry = if self.children.is_some() {
            client.stat_for_tree(path)?
        } else {
            client.stat(path)?
        };
        if move_metadata(&entry) != self.metadata {
            return Err(remote_source_changed());
        }
        let Some(children) = &self.children else {
            return client.remove_file(path);
        };
        for (name, child) in children {
            child.remove_verified_tree(client, &remote_child_path(path, name), progress)?;
        }
        if client.list_dir(path)?.iter().any(|entry| !matches!(entry.name().as_str(), "." | "..")) {
            return Err(remote_source_changed());
        }
        check_remote_move_cancel(progress)?;
        client.remove_dir(path)
    }
}

pub(super) fn remote_move_link(path: &Path) -> io::Error {
    io::Error::new(io::ErrorKind::Unsupported,
        format!("Nie można przenieść między lokalizacjami dowiązania symbolicznego „{}”.", display_name(path)))
}

fn move_metadata(file: &RemoteFile) -> RemoteMetadata {
    let mut metadata = file.metadata().clone();
    metadata.accessed = None;
    metadata
}

fn remote_source_changed() -> io::Error {
    io::Error::other("Folder lub plik źródłowy zmienił się podczas przenoszenia.")
}

fn check_remote_move_cancel(progress: &ProgressReporter) -> io::Result<()> {
    if progress.is_canceled() {
        return Err(io::Error::other("Anulowano usuwanie źródła."));
    }
    Ok(())
}

/// WebDAV removes a folder with everything in it. Under a fresh name nobody else adds a file
/// between the check and the removal. Returns false when the folder is not empty.
pub(super) fn remove_empty_webdav_folder(client: &mut RemoteClient, path: &Path) -> io::Result<bool> {
    let staged = remote_staging_path(path)?;
    publish_remote_item(client, path, &staged)?;
    let removed = client.list_dir(&staged).and_then(|entries| {
        if entries.iter().any(|entry| !matches!(entry.name().as_str(), "." | "..")) {
            return Ok(false);
        }
        client.remove_dir(&staged).map(|()| true)
    });
    if !matches!(removed, Ok(true)) && let Err(error) = publish_remote_item(client, &staged, path) {
        return Err(io::Error::other(format!(
            "Folder źródłowy pozostał na serwerze pod nazwą {}. {error}", remote_shell_path(&staged))));
    }
    removed
}

pub(super) fn remote_staging_path(destination: &Path) -> io::Result<PathBuf> {
    let parent = remote_parent_path(destination)
        .ok_or_else(|| io::Error::other("Brak folderu docelowego"))?;
    let id = windows::core::GUID::new().map_err(|error| io::Error::other(error.to_string()))?;
    // FTP servers may omit dotfiles from directory listings used for cleanup.
    Ok(remote_child_path(
        &parent,
        &format!("amigafm-transfer-{id:?}.part"),
    ))
}

fn remote_workspace(client: &mut RemoteClient, destination: &Path) -> io::Result<PathBuf> {
    let directory = remote_staging_path(destination)?;
    client.create_dir(&directory)?;
    Ok(directory)
}

fn publish_remote_item(
    client: &mut RemoteClient,
    incoming: &Path,
    destination: &Path,
) -> io::Result<()> {
    if let RemoteClient::WebDav(_, http) = client {
        return http.move_without_overwrite(incoming, destination);
    }
    if ftp_lookup::is_taken(client, destination)? {
        return Err(io::Error::new(
            io::ErrorKind::AlreadyExists,
            "W międzyczasie powstała pozycja docelowa. Ponów operację, aby rozstrzygnąć konflikt.",
        ));
    }
    // SFTP v3 also refuses a collision on the server. FTP and NFS can only be checked before rename.
    client.rename(incoming, destination)
}

fn remote_staging_path_exists(client: &mut RemoteClient, path: &Path) -> io::Result<bool> {
    if matches!(client, RemoteClient::Sftp(_)) {
        // The SFTP wrapper reports all stat failures as missing, including a lost connection.
        let parent =
            remote_parent_path(path).ok_or_else(|| io::Error::other("Brak folderu roboczego"))?;
        let name = path
            .file_name()
            .ok_or_else(|| io::Error::other("Brak nazwy pozycji roboczej"))?;
        return Ok(client
            .list_dir(&parent)?
            .iter()
            .any(|item| item.path().file_name() == Some(name)));
    }
    client.exists(path)
}

fn replace_remote_item(
    client: &mut RemoteClient,
    incoming: &Path,
    destination: &Path,
    backup: &Path,
    approved: &RemoteState,
) -> io::Result<()> {
    client.rename(destination, backup)?;
    let committed = if remote_state(client, backup).is_ok_and(|state| approved.is_same_version(&state)) {
        publish_remote_item(client, incoming, destination)
    } else {
        Err(io::Error::other(
            "Plik na serwerze zmienił się od czasu potwierdzenia",
        ))
    };
    if let Err(error) = committed {
        if let Err(rollback) = publish_remote_item(client, backup, destination) {
            return Err(io::Error::other(format!(
                "Nie zapisano nowej wersji. {error}. Kopię poprzedniego elementu zachowano pod {}. {rollback}",
                remote_shell_path(backup)
            )));
        }
        return Err(error);
    }
    let _ = remove_existing_remote_with_client(client, backup);
    Ok(())
}

pub(super) unsafe fn copy_with_remote_replacement(
    client: &mut RemoteClient,
    destination: &Path,
    source_version: Option<String>,
    progress: &mut ProgressReporter,
    copy: impl FnOnce(&mut RemoteClient, &Path, &mut ProgressReporter) -> io::Result<OperationResult>,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    let replacement = if let Some(approved) = remote_target(client, destination, progress)? {
        let details = source_version.into_iter().chain([approved.version()]).collect();
        match progress.ask_server_conflict(destination, approved.is_dir, details)? {
            ConflictChoice::Skip => return Ok(OperationResult::Skipped),
            ConflictChoice::Cancel => return Ok(OperationResult::Canceled),
            ConflictChoice::Replace if !approved.is_dir => Some((approved, remote_workspace(client, destination)?)),
            ConflictChoice::Replace | ConflictChoice::Merge | ConflictChoice::KeepBoth => {
                return Err(transfer_merge::unexpected_conflict_choice());
            }
        }
    } else {
        None
    };
    let payload = match &replacement {
        Some((_, workspace)) => remote_child_path(workspace, "payload"),
        None => remote_staging_path(destination)?,
    };
    let result = progress.publish_copy(|progress| match copy(client, &payload, progress) {
        Ok(OperationResult::Done) if progress.is_canceled() => Ok(OperationResult::Canceled),
        Ok(OperationResult::Done) => {
            progress.update("Zapisywanie pozycji w miejscu docelowym.", None, Some(destination));
            match &replacement {
                Some((approved, workspace)) => replace_remote_item(
                    client,
                    &payload,
                    destination,
                    &remote_child_path(workspace, "previous"),
                    approved,
                ),
                None => publish_remote_item(client, &payload, destination),
            }
            .map(|()| OperationResult::Done)
        }
        result => result,
    });
    let clean = matches!(&result, Ok(OperationResult::Done))
        || (remove_existing_remote_with_client(client, &payload).is_ok()
            && remote_staging_path_exists(client, &payload).is_ok_and(|exists| !exists));
    if let Some((_, workspace)) = replacement {
        let backup = remote_child_path(&workspace, "previous");
        if !clean
            || !remote_staging_path_exists(client, &backup).is_ok_and(|exists| !exists)
            || client.remove_dir(&workspace).is_err()
        {
            progress.record_remote_staging_path(&workspace);
        }
    } else if !clean {
        progress.record_remote_staging_path(&payload);
    }
    result
}

pub(super) unsafe fn move_with_remote_replacement(
    client: &mut RemoteClient,
    source: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    let Some(approved) = remote_target(client, destination, progress)? else {
        publish_remote_item(client, source, destination)?;
        return Ok(OperationResult::Done);
    };
    match progress.ask_server_conflict(destination, approved.is_dir, vec![approved.version()])? {
        ConflictChoice::Skip => return Ok(OperationResult::Skipped),
        ConflictChoice::Cancel => return Ok(OperationResult::Canceled),
        ConflictChoice::Replace if !approved.is_dir => {}
        ConflictChoice::Replace | ConflictChoice::Merge | ConflictChoice::KeepBoth => {
            return Err(transfer_merge::unexpected_conflict_choice());
        }
    }
    let workspace = remote_workspace(client, destination)?;
    let backup = remote_child_path(&workspace, "previous");
    let result = replace_remote_item(client, source, destination, &backup, &approved);
    if !remote_staging_path_exists(client, &backup).is_ok_and(|exists| !exists)
        || client.remove_dir(&workspace).is_err()
    {
        progress.record_remote_staging_path(&workspace);
    }
    result.map(|()| OperationResult::Done)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn folder(name: &str) -> PathBuf {
        let path = unique_temp_file_path("AmigaFmTests", name).unwrap();
        fs::create_dir(&path).unwrap();
        path
    }

    pub(super) fn keep_both_progress() -> (ProgressReporter, Receiver<ProgressEvent>) {
        let (events, receiver) = mpsc::channel();
        let (answer, answers) = mpsc::channel();
        answer.send(ConflictChoice::KeepBoth).unwrap();
        let progress = ProgressReporter::new(
            events,
            null_mut(),
            Arc::new(AtomicBool::new(false)),
            "transfer",
            ItemCounts::default(),
            answers,
        );
        (progress, receiver)
    }

    #[test]
    fn cloud_tree_waits_outside_provider_until_ready() {
        for provider in cloud_folders::Provider::ALL {
            check_cloud_tree(provider);
        }
    }

    fn check_cloud_tree(provider: cloud_folders::Provider) {
        let home = tempfile::tempdir().unwrap();
        let hidden = home.path().join("input");
        let synced = home.path().join("sync");
        let dest = synced.join("folder");
        fs::create_dir(&hidden).unwrap();
        fs::create_dir(&synced).unwrap();
        let (mut progress, _events) = keep_both_progress();
        progress.transfer_roots = cloud_folders::Snapshot::registered_fixture(
            provider, synced.clone());
        let result = unsafe {
            stage_from_source(Some(&hidden), &dest, &mut progress, LocalCopyMode::Ask, |staged, _| {
                assert!(!staged.starts_with(&synced));
                fs::create_dir(staged)?;
                for n in 1..=7 {
                    fs::write(staged.join(format!("{n}.mp3")), [n; 32])?;
                    assert_eq!(fs::read_dir(&synced)?.count(), 0);
                }
                Ok(OperationResult::Done)
            })
        }.unwrap();
        assert!(result.0 == OperationResult::Done);
        assert!(hidden.exists());
        assert_eq!(fs::read_dir(&synced).unwrap().count(), 1);
        assert_eq!(fs::read_dir(&dest).unwrap().count(), 7);
        for n in 1..=7 {
            assert_eq!(fs::read(dest.join(format!("{n}.mp3"))).unwrap(), [n; 32]);
        }
    }

    #[test]
    fn cloud_tree_never_overwrites_a_late_target_or_publishes_a_canceled_copy() {
        let home = tempfile::tempdir().unwrap();
        let source = home.path().join("input");
        let synced = home.path().join("sync");
        let dest = synced.join("folder");
        fs::create_dir(&source).unwrap();
        fs::create_dir(&synced).unwrap();
        let (mut progress, _events) = keep_both_progress();
        progress.transfer_roots = cloud_folders::Snapshot::registered_fixture(
            cloud_folders::Provider::Dropbox, synced.clone());
        for race in [false, true] {
            let mut temporary = PathBuf::new();
            let result = unsafe {
                stage_from_source(Some(&source), &dest, &mut progress, LocalCopyMode::Ask, |p, _| {
                    temporary = p.to_owned();
                    assert!(!temporary.starts_with(&synced));
                    fs::create_dir(p)?;
                    fs::write(p.join("new"), b"new")?;
                    if !race { return Ok(OperationResult::Canceled); }
                    fs::create_dir(&dest)?;
                    fs::write(dest.join("other"), b"other")?;
                    Ok(OperationResult::Done)
                })
            };
            assert!(!temporary.parent().unwrap().exists());
            if race {
                assert!(result.is_err());
                assert_eq!(fs::read(dest.join("other")).unwrap(), b"other");
                assert!(!dest.join("new").exists());
            } else {
                assert!(result.unwrap().0 == OperationResult::Canceled);
                assert!(!dest.exists());
            }
        }
    }

    #[test]
    fn between_cloud_roots_on_one_disk_copies_and_compares_a_tree() {
        let root = folder("cloud-roots");
        let from = root.join("first");
        let to = root.join("second");
        let source = from.join("folder");
        let target = to.join("folder");
        fs::create_dir_all(source.join("podfolder")).unwrap();
        fs::create_dir(&to).unwrap();
        fs::write(source.join("podfolder").join("Łódź.txt"), b"abra").unwrap();
        let initial=LocalPathState::read(&source).unwrap();
        let (mut progress,_receiver) = keep_both_progress();
        progress.transfer_roots = cloud_folders::Snapshot::registered_fixture(cloud_folders::Provider::ICloudDrive,from);
        progress.transfer_roots.register_test_root(cloud_folders::Provider::Dropbox,to);
        let route = cloud_move::route(&progress.transfer_roots,&source,&target).unwrap();
        assert_eq!(route, cloud_move::Route::Across);
        let counts = summarize_path(&source).unwrap();
        assert!(unsafe {move_item(&source,&target,counts,&mut progress,None)}.unwrap() == OperationResult::Done);
        assert!(!source.exists());
        assert!(!initial.same_object(&LocalPathState::read(&target).unwrap()));
        assert_eq!(fs::read(target.join("podfolder").join("Łódź.txt")).unwrap(), b"abra");
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn locked_rename_does_not_fall_back_to_copy_and_delete() {
        let root = folder("cloud-locked-rename");
        let from=root.join("a");
        let to=root.join("b");
        fs::write(&from,b"old").unwrap();
        let lock=fs::OpenOptions::new().read(true).share_mode(FILE_SHARE_READ).open(&from).unwrap();
        let (mut progress,_receiver)=keep_both_progress();
        let counts=summarize_path(&from).unwrap();
        let result=unsafe {move_item(&from,&to,counts,&mut progress,None)};
        assert!(result.as_ref().is_err_and(cloud_move::is_busy));
        assert!(progress.replacement_requires_bin);
        assert!(!to.exists());
        drop(lock);
        assert_eq!(fs::read(&from).unwrap(),b"old");
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn staging_a_new_file_preserves_a_destination_created_during_the_write() {
        let directory = folder("new-file-race");
        let destination = directory.join("archive.zip");
        let result = stage_local_file(&destination, None, |payload| {
            fs::write(payload, b"prepared file")?;
            fs::write(&destination, b"concurrent file")
        });
        assert!(result.is_err());
        assert_eq!(fs::read(&destination).unwrap(), b"concurrent file");
        assert_eq!(fs::read_dir(&directory).unwrap().count(), 1);
        fs::remove_dir_all(directory).unwrap();
    }

    #[test]
    fn a_failed_publication_keeps_previous_save_counts_in_the_details() {
        let directory = folder("transfer-publication-counts");
        let destination = directory.join("nowy.txt");
        let (events, receiver) = mpsc::channel();
        let (_answer, answers) = mpsc::channel();
        let file = ItemCounts { files: 1, directories: 0, bytes: 4 };
        let mut progress = ProgressReporter::new(
            events,
            null_mut(),
            Arc::new(AtomicBool::new(false)),
            "kopiowanie",
            file.added(file),
            answers,
        );
        progress.report_saved_counts = true;
        progress.add_counts(file, "Zapisano poprzedni plik.", None, None);

        let result = unsafe {
            stage_local_item(&destination, &mut progress, |staged, progress| {
                fs::write(staged, b"copy")?;
                progress.add_counts(file, "Przygotowano kopię pliku.", None, None);
                fs::write(&destination, b"another process")?;
                Ok(OperationResult::Done)
            })
        };
        let Err(error) = result else { panic!("the destination must be preserved") };
        assert_eq!(fs::read(&destination).unwrap(), b"another process");
        progress.finish("Błąd zapisu", "Błąd zapisu".into(), WorkerOutcome::Error(error.to_string()));

        let events: Vec<_> = receiver.try_iter().collect();
        assert!(events.iter().any(|event| matches!(event, ProgressEvent::Measured(lines, Some(99)) if lines.iter().any(|line| line == "Zapisane pliki: 1 z 2"))));
        assert!(!events.iter().any(|event| matches!(event, ProgressEvent::Measured(_, Some(100)))));
        let Some(ProgressEvent::Finished { lines, speech, .. }) = events.last() else {
            panic!("missing transfer summary")
        };
        assert!(lines.iter().any(|line| line == "Procent: 50%"));
        assert!(lines.iter().any(|line| line == "Zapisane pliki: 1 z 2"));
        assert_eq!(speech, "Błąd zapisu");
        fs::remove_dir_all(directory).unwrap();
    }

    #[test]
    fn successful_file_transfer_keeps_details_without_speaking_progress_or_the_count() {
        let (events, receiver) = mpsc::channel();
        let (_answer, answers) = mpsc::channel();
        let file = ItemCounts { files: 1, directories: 0, bytes: 4 };
        let mut progress = ProgressReporter::new(
            events, null_mut(), Arc::new(AtomicBool::new(false)), "kopiowanie", file, answers,
        );
        progress.report_saved_counts = true;
        progress.add_counts(file, "Zapisano plik.", None, None);
        progress.finish("Kopiowanie ukończone.", String::new(), WorkerOutcome::Success);
        let Some(ProgressEvent::Finished { lines, speech, outcome }) = receiver.try_iter().last() else {
            panic!("missing transfer summary")
        };
        assert!(lines.iter().any(|line| line == "Procent: 100%"));
        assert!(lines.iter().any(|line| line == "Zapisane pliki: 1 z 1"));
        assert!(speech.is_empty());
        assert!(outcome == WorkerOutcome::Success);
    }

    #[test]
    fn archive_move_removes_unchanged_sources_and_preserves_a_changed_tree() {
        let directory = folder("archive-source-check");
        let source = directory.join("folder");
        fs::create_dir(&source).unwrap();
        let child = source.join("Treść.txt");
        fs::write(&child, b"archive contents").unwrap();
        let before = MoveSourceSnapshot::capture(None, &source).unwrap();
        fs::write(&child, b"new contents on disk").unwrap();
        let cancel = AtomicBool::new(false);
        assert!(remove_local_move_source(&source, &before, &cancel, "Źródło zmieniło się podczas pakowania").is_err());
        assert_eq!(fs::read(&child).unwrap(), b"new contents on disk");
        let current = MoveSourceSnapshot::capture(None, &source).unwrap();
        remove_local_move_source(&source, &current, &cancel, "Źródło zmieniło się podczas pakowania").unwrap();
        assert_eq!(fs::read_dir(&directory).unwrap().count(), 0);
        fs::remove_dir(directory).unwrap();
    }

    #[test]
    fn keep_both_preserves_existing_names_and_reports_the_path_it_published() {
        let dir = folder("keep-both-files");
        let destination = dir.join("Żółć.txt");
        let next = dir.join("Żółć (2).txt");
        let occupied_during_copy = dir.join("Żółć (3).txt");
        fs::write(&destination, b"existing").unwrap();
        fs::write(&next, b"previous copy").unwrap();
        let (mut progress, events) = keep_both_progress();

        let result = unsafe {
            stage_local_item(&destination, &mut progress, |staged, _| {
                fs::write(staged, b"new copy")?;
                fs::write(&occupied_during_copy, b"concurrent write")?;
                Ok(OperationResult::Done)
            })
        }
        .unwrap();
        assert!(result == OperationResult::Done);
        assert!(matches!(
            events.try_recv(),
            Ok(ProgressEvent::Conflict {
                can_keep_both: true,
                ..
            })
        ));
        assert_eq!(fs::read(&destination).unwrap(), b"existing");
        assert_eq!(fs::read(&next).unwrap(), b"previous copy");
        assert_eq!(
            fs::read(&occupied_during_copy).unwrap(),
            b"concurrent write"
        );
        assert_eq!(fs::read(dir.join("Żółć (4).txt")).unwrap(), b"new copy");
        assert_eq!(fs::read_dir(&dir).unwrap().count(), 4);
        progress.finish(
            "Zakończono",
            "Zakończono kopiowanie".into(),
            WorkerOutcome::Success,
        );
        let event = events
            .try_iter()
            .find(|event| matches!(event, ProgressEvent::Finished { .. }));
        let Some(ProgressEvent::Finished { lines, speech, .. }) = event else {
            panic!("missing transfer summary")
        };
        assert!(
            lines
                .iter()
                .any(|line| line == "Zapisano jako: Żółć (4).txt")
        );
        assert!(speech.contains("Zapisano jako Żółć (4).txt"));
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn keep_both_moves_a_folder_without_merging_or_changing_the_previous_folder() {
        let dir = folder("keep-both-folders");
        let source = dir.join("source").join("Archiwum.2026");
        let destination = dir.join("target").join("Archiwum.2026");
        fs::create_dir_all(&source).unwrap();
        fs::create_dir_all(&destination).unwrap();
        fs::write(source.join("nowy.txt"), b"new").unwrap();
        fs::write(destination.join("stary.txt"), b"existing").unwrap();
        let (mut progress, _) = keep_both_progress();
        let result = unsafe {
            move_item(
                &source,
                &destination,
                summarize_path(&source).unwrap(),
                &mut progress,
                None,
            )
        }
        .unwrap();
        assert!(result == OperationResult::Done);
        assert!(!source.try_exists().unwrap());
        assert_eq!(
            fs::read(destination.join("stary.txt")).unwrap(),
            b"existing"
        );
        assert_eq!(fs::read_dir(&destination).unwrap().count(), 1);
        assert_eq!(
            fs::read(dir.join("target/Archiwum.2026 (2)/nowy.txt")).unwrap(),
            b"new"
        );
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn local_move_keeps_a_changed_source_and_reports_the_numbered_copy() {
        let dir = folder("local-move-source-change");
        let source = dir.join("source").join("Katalog");
        let target_folder = dir.join("target");
        let destination = target_folder.join("Katalog");
        let numbered_destination = target_folder.join("Katalog (2)");
        fs::create_dir_all(&source).unwrap();
        fs::create_dir_all(&destination).unwrap();
        let child = source.join("Treść.txt");
        fs::write(&child, b"initial file").unwrap();
        fs::write(destination.join("Treść.txt"), b"previous destination").unwrap();

        let (events, receiver) = mpsc::channel();
        let (answer, answers) = mpsc::channel();
        let summary = summarize_path(&source).unwrap();
        let mut progress = ProgressReporter::new(
            events,
            null_mut(),
            Arc::new(AtomicBool::new(false)),
            "przenoszenie",
            summary,
            answers,
        );
        let change = std::thread::spawn(move || {
            loop {
                if matches!(
                    receiver.recv_timeout(Duration::from_secs(5)).unwrap(),
                    ProgressEvent::Conflict { can_keep_both: true, .. }
                ) {
                    break;
                }
            }
            fs::write(child, b"source changed while confirming the operation").unwrap();
            answer.send(ConflictChoice::KeepBoth).unwrap();
        });

        let result = unsafe { move_item(&source, &destination, summary, &mut progress, None) };
        change.join().unwrap();
        let verified_files = [
            fs::read(source.join("Treść.txt")),
            fs::read(destination.join("Treść.txt")),
            fs::read(numbered_destination.join("Treść.txt")),
        ];
        fs::remove_dir_all(dir).unwrap();

        let [source_bytes, prior_bytes, copy_bytes] = verified_files;
        let changed = b"source changed while confirming the operation";
        assert_eq!(source_bytes.expect("the edited source must remain"), changed);
        assert_eq!(prior_bytes.unwrap(), b"previous destination");
        assert_eq!(copy_bytes.unwrap(), changed);
        let error = result.err().expect("the move only published a copy");
        assert!(error.to_string().contains("Źródło zmieniło się podczas przenoszenia"));
        assert_eq!(progress.partial_move_destination.as_deref(), Some(numbered_destination.as_path()));
    }

    #[test]
    fn finishing_a_local_move_leaves_the_new_source_and_previously_saved_copy() {
        let dir = folder("local-move-after-publication");
        let source = dir.join("source");
        let destination = dir.join("destination");
        fs::create_dir(&source).unwrap();
        let child = source.join("Treść.txt");
        fs::write(&child, b"initial file").unwrap();

        let before = MoveSourceSnapshot::capture(None, &source).unwrap();
        let (mut progress, _events) = keep_both_progress();
        assert!(unsafe { copy_item(&source, &destination, destination.parent().unwrap(), summarize_path(&source).unwrap(), &mut progress) }.unwrap().0 == OperationResult::Done);
        fs::write(&child, b"source edited after the copy was saved").unwrap();

        let error = finish_local_move_from_copy(&source, &destination, &before, &mut progress).unwrap_err();
        assert!(error.to_string().contains("Źródło zmieniło się podczas przenoszenia"));
        assert_eq!(progress.partial_move_destination.as_deref(), Some(destination.as_path()));
        assert_eq!(fs::read(&child).unwrap(), b"source edited after the copy was saved");
        assert_eq!(fs::read(destination.join("Treść.txt")).unwrap(), b"initial file");
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn canceled_keep_both_never_publishes_the_staged_copy() {
        let dir = folder("canceled-keep-both");
        let destination = dir.join("plik.txt");
        fs::write(&destination, b"existing").unwrap();
        let (mut progress, _) = keep_both_progress();
        let result = unsafe {
            stage_local_item(&destination, &mut progress, |staged, progress| {
                fs::write(staged, b"part of new file")?;
                progress.cancel_flag.store(true, Ordering::Release);
                Ok(OperationResult::Done)
            })
        }
        .unwrap();
        assert!(result == OperationResult::Canceled);
        assert_eq!(fs::read(&destination).unwrap(), b"existing");
        assert_eq!(fs::read_dir(&dir).unwrap().count(), 1);
        assert!(progress.numbered_copies.is_empty());
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn keep_both_preserves_the_extension_at_the_windows_name_limit() {
        let dir = folder("keep-both-long-name");
        let base = "a".repeat(246);
        let destination = dir.join(format!("{base}🦀abc.txt"));
        fs::write(&destination, b"existing").unwrap();
        let (mut progress, _) = keep_both_progress();
        let result = unsafe {
            stage_local_item(&destination, &mut progress, |staged, _| {
                fs::write(staged, b"new data")?;
                Ok(OperationResult::Done)
            })
        }
        .unwrap();
        assert!(result == OperationResult::Done);
        assert_eq!(fs::read(&destination).unwrap(), b"existing");
        assert_eq!(
            fs::read(dir.join(format!("{base} (2).txt"))).unwrap(),
            b"new data"
        );
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn a_local_move_detects_a_replaced_file_even_with_the_same_size_and_timestamp() {
        let dir = folder("local-move-source");
        let source = dir.join("Źródło");
        fs::create_dir(&source).unwrap();
        let child = source.join("notatka.txt");
        fs::write(&child, b"stara").unwrap();
        let file_before = MoveSourceSnapshot::capture(None, &child).unwrap();
        let folder_before = MoveSourceSnapshot::capture(None, &source).unwrap();
        assert!(MoveSourceSnapshot::capture(None, &source).unwrap() == folder_before);

        let modified = fs::metadata(&child).unwrap().modified().unwrap();
        fs::rename(&child, dir.join("stara-notatka.txt")).unwrap();
        fs::write(&child, b"nowa!").unwrap();
        fs::OpenOptions::new()
            .write(true)
            .open(&child)
            .unwrap()
            .set_times(fs::FileTimes::new().set_modified(modified))
            .unwrap();
        assert_eq!(fs::metadata(&child).unwrap().modified().unwrap(), modified);
        assert!(MoveSourceSnapshot::capture(None, &child).unwrap() != file_before);
        assert!(MoveSourceSnapshot::capture(None, &source).unwrap() != folder_before);
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn an_interrupted_replacement_preserves_the_previous_destination() {
        let dir = folder("untouched-destination");
        let destination = dir.join("plik.txt");
        fs::write(&destination, b"stara wersja").unwrap();
        {
            let stage = LocalStage::new(&destination).unwrap();
            fs::write(stage.payload(), b"fragment nowej wersji").unwrap();
        }
        assert_eq!(fs::read(&destination).unwrap(), b"stara wersja");
        assert_eq!(fs::read_dir(&dir).unwrap().count(), 1);
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn a_completed_replacement_preserves_a_destination_created_without_consent() {
        let dir = folder("replace-destination");
        let destination = dir.join("plik.txt");
        let mut stage = LocalStage::new(&destination).unwrap();
        fs::write(stage.payload(), b"pelna wersja").unwrap();
        fs::write(&destination, b"rownolegly plik").unwrap();
        assert!(stage.commit(&destination, None).is_err());
        assert_eq!(fs::read(&destination).unwrap(), b"rownolegly plik");
        let old = LocalPathState::read(&destination).unwrap();
        fs::write(&destination, b"inny plik").unwrap();
        assert!(stage.commit(&destination, Some(old)).is_err());
        assert_eq!(fs::read(&destination).unwrap(), b"inny plik");
        stage
            .commit(
                &destination,
                Some(LocalPathState::read(&destination).unwrap()),
            )
            .unwrap();
        drop(stage);
        assert_eq!(fs::read(&destination).unwrap(), b"pelna wersja");
        assert_eq!(fs::read_dir(&dir).unwrap().count(), 1);
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn checks_aliases_and_rejects_remote_names_that_can_escape() {
        let dir = folder("same-destination");
        let child = dir.join("Sub");
        fs::create_dir(&child).unwrap();
        assert!(validate_local_destination(&child, &dir.join(".")).is_err());
        assert!(validate_local_destination(&dir, &child).is_err());
        assert!(local_child(&dir, "Zażółć.txt").is_ok());
        for invalid in [
            "..",
            "../outside",
            r"C:\outside",
            "stream:alternate",
            "NUL.txt",
        ] {
            assert!(local_child(&dir, invalid).is_err());
        }
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn extracting_part_of_an_archive_can_be_canceled_without_overwriting_output() {
        let dir = folder("canceled-unpack");
        let existing = dir.join("plik.txt");
        fs::write(&existing, b"stara wersja").unwrap();
        let (events, _receiver) = mpsc::channel();
        let (_answer, answers) = mpsc::channel();
        let cancel = Arc::new(AtomicBool::new(false));
        let mut progress = ProgressReporter::new(
            events,
            null_mut(),
            cancel.clone(),
            "Wypakowywanie",
            ItemCounts::default(),
            answers,
        );
        let mut tally = ExtractionTally::default();
        let result = unsafe {
            extract_to_stage(&dir, &mut progress, &mut tally, |staging, _| {
                fs::write(staging.join("plik.txt"), b"fragment")?;
                cancel.store(true, Ordering::Release);
                Ok(())
            })
        };
        assert_eq!(result.unwrap_err().kind(), io::ErrorKind::Interrupted);
        assert_eq!(fs::read(&existing).unwrap(), b"stara wersja");
        assert_eq!((tally.saved, tally.skipped), (0, 0));
        assert_eq!(fs::read_dir(&dir).unwrap().count(), 1);
        fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn new_archive_destination_is_published_only_after_extraction_finishes() {
        let directory = folder("new-extraction-folder");
        let destination = directory.join("Nazwane wypakowanie");
        let (events, _receiver) = mpsc::channel();
        let (_answer, answers) = mpsc::channel();
        let cancel = Arc::new(AtomicBool::new(false));
        let mut progress = ProgressReporter::new(
            events,
            null_mut(),
            cancel.clone(),
            "Wypakowywanie",
            ItemCounts::default(),
            answers,
        );
        let mut tally = ExtractionTally::default();
        let interrupted = unsafe {
            extract_to_stage(&destination, &mut progress, &mut tally, |staging, _| {
                assert!(!destination.exists());
                fs::write(staging.join("plik.txt"), b"fragment")?;
                cancel.store(true, Ordering::Release);
                Ok(())
            })
        };
        assert_eq!(interrupted.unwrap_err().kind(), io::ErrorKind::Interrupted);
        assert!(!destination.exists());
        assert_eq!(fs::read_dir(&directory).unwrap().count(), 0);
        assert_eq!((tally.saved, tally.skipped), (0, 0));

        cancel.store(false, Ordering::Release);
        unsafe {
            extract_to_stage(&destination, &mut progress, &mut tally, |staging, _| {
                assert!(!destination.exists());
                fs::write(staging.join("plik.txt"), b"pelna wersja")
            })
        }
        .unwrap();
        assert_eq!(
            fs::read(destination.join("plik.txt")).unwrap(),
            b"pelna wersja"
        );
        assert_eq!(fs::read_dir(&directory).unwrap().count(), 1);
        assert_eq!((tally.saved, tally.skipped), (1, 0));
        fs::remove_dir_all(directory).unwrap();
    }
}

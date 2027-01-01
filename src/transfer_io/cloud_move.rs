//! Same-tree moves of Windows Cloud Files must not force a download or a
//! copy/delete cycle just because a name is taken. Never treat arbitrary
//! reparse points (especially links and mount points) as placeholders.
use super::*;
use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_TAG_INFO, FileAttributeTagInfo};
use windows_sys::Win32::System::SystemServices::IO_REPARSE_TAG_CLOUD;

// Older Windows compatibility settings can present placeholders as normal
// files even for handles opened with FILE_FLAG_OPEN_REPARSE_POINT. Scope the
// override to this worker and restore its previous state on all return paths.
type SetMode = unsafe extern "system" fn(i8) -> i8;

pub(crate) struct CloudMetadata {
    previous: Option<(SetMode, i8)>,
    _thread: std::marker::PhantomData<std::rc::Rc<()>>,
}

impl Drop for CloudMetadata {
    fn drop(&mut self) {
        if let Some((set, old)) = self.previous {
            unsafe {
                set(old);
            }
        }
    }
}

pub(crate) fn visible_metadata() -> CloudMetadata {
    use windows_sys::Win32::System::LibraryLoader::{GetModuleHandleW, GetProcAddress};
    static SET: std::sync::OnceLock<Option<SetMode>> = std::sync::OnceLock::new();
    let set = SET.get_or_init(|| unsafe {
        let module = GetModuleHandleW("ntdll.dll\0".encode_utf16().collect::<Vec<_>>().as_ptr());
        if module.is_null() {
            return None;
        }
        let proc = GetProcAddress(
            module,
            c"RtlSetThreadPlaceholderCompatibilityMode".as_ptr().cast(),
        )?;
        Some(std::mem::transmute::<
            unsafe extern "system" fn() -> isize,
            SetMode,
        >(proc))
    });
    let previous = set.and_then(|set| {
        let old = unsafe { set(2) }; // PHCM_EXPOSE_PLACEHOLDERS
        (old >= 0).then_some((set, old))
    });
    CloudMetadata {
        previous,
        _thread: std::marker::PhantomData,
    }
}

fn cloud_tag(tag: u32) -> bool {
    tag & !0xf000 == IO_REPARSE_TAG_CLOUD
}

fn attribute_tag(file: &fs::File) -> io::Result<FILE_ATTRIBUTE_TAG_INFO> {
    let mut tag: FILE_ATTRIBUTE_TAG_INFO = unsafe { std::mem::zeroed() };
    if unsafe {
        GetFileInformationByHandleEx(
            file.as_raw_handle(),
            FileAttributeTagInfo,
            (&mut tag as *mut FILE_ATTRIBUTE_TAG_INFO).cast(),
            size_of::<FILE_ATTRIBUTE_TAG_INFO>() as u32,
        )
    } == 0
    {
        return Err(io::Error::last_os_error());
    }
    Ok(tag)
}

pub(super) fn cloud_handle(file: &fs::File) -> io::Result<bool> {
    Ok(cloud_tag(attribute_tag(file)?.ReparseTag))
}

pub(super) fn cloud_file(path: &Path, state: &LocalPathState) -> io::Result<bool> {
    if state.kind != FILE_ATTRIBUTE_REPARSE_POINT {
        return Ok(false);
    }
    cloud_handle(&LocalPathState::open_metadata(path)?)
}

// A shared cloud ancestor excludes two unrelated providers on the same drive.
fn in_one_tree(source: &Path, destination: &Path) -> bool {
    let Some(parent) = source
        .parent()
        .and_then(|p| p.ancestors().find(|a| destination.starts_with(a)))
    else {
        return false;
    };
    if !parent.is_absolute() || parent.parent().is_none() {
        return false;
    }
    LocalPathState::open_metadata(parent)
        .and_then(|f| cloud_handle(&f))
        .unwrap_or(false)
}

pub(crate) fn details(source: Option<&Path>, destination: &Path) -> Vec<String> {
    source.and_then(|path| local_version("Źródło", path)).into_iter()
        .chain(local_version("W folderze docelowym", destination)).collect()
}

pub(crate) fn local_version(title: &str, path: &Path) -> Option<String> {
    let info = fs::symlink_metadata(path).ok()?;
    let date = info.modified().ok().and_then(format_system_time_label);
    Some(version(title, info.is_dir(), info.len(), date))
}

pub(crate) fn version(title: &str, is_folder: bool, size: u64, date: Option<String>) -> String {
    let size = if is_folder {
        "folder".to_owned()
    } else {
        format_bytes(size).replace('.', ",")
    };
    let date = date.map(|date| format!(", {date}")).unwrap_or_default();
    format!("{title}, {size}{date}")
}

fn changed() -> io::Error {
    io::Error::other(
        "Plik zmienił się po wyświetleniu pytania. Sprawdź obie wersje i spróbuj ponownie.",
    )
}

fn lock_file(path: &Path, expected: &LocalPathState) -> io::Result<fs::File> {
    let file = undo_rename_source(path)?;
    if expected.file_index == [0, 0]
        || expected.is_directory()
        || LocalPathState::read_handle(&file)? != *expected
        || expected.kind != 0 && !cloud_handle(&file)?
    {
        return Err(changed());
    }
    Ok(file)
}

pub(crate) fn reason(error: &io::Error) -> String {
    use windows_sys::Win32::Foundation::*;
    match error.raw_os_error().map(|n| n as u32) {
        Some(ERROR_CLOUD_FILE_PROVIDER_NOT_RUNNING | ERROR_CLOUD_FILE_PROVIDER_TERMINATED |
            ERROR_CLOUD_FILE_NOT_UNDER_SYNC_ROOT) =>
            "Folder chmury jest odłączony. Włącz synchronizację i sprawdź folder w aplikacji dostawcy.".into(),
        Some(ERROR_CLOUD_FILE_AUTHENTICATION_FAILED) =>
            "Chmura wymaga zalogowania. Sprawdź konto w aplikacji dostawcy.".into(),
        Some(ERROR_CLOUD_FILE_NETWORK_UNAVAILABLE | ERROR_CLOUD_FILE_REQUEST_TIMEOUT | ERROR_FILE_OFFLINE) =>
            "Plik w chmurze jest niedostępny. Sprawdź połączenie lub pobierz plik na komputer.".into(),
        Some(ERROR_CLOUD_FILE_NOT_IN_SYNC) =>
            "Chmura nie potwierdziła synchronizacji. Sprawdź stan pliku w aplikacji dostawcy.".into(),
        Some(ERROR_DISK_FULL | ERROR_HANDLE_DISK_FULL) =>
            "Brak miejsca na dysku. Sprawdź dyski źródła, celu i pamięci podręcznej chmury.".into(),
        _ if is_busy(error) =>
            "Plik jest używany. Zamknij jego podgląd lub poczekaj na zakończenie synchronizacji.".into(),
        _ => error.to_string(),
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum Route { Ordinary, Within, Across }

fn check_status(status: u32) -> io::Result<()> {
    use windows_sys::Win32::Storage::CloudFilters::*;
    use windows_sys::Win32::Foundation::{ERROR_CLOUD_FILE_PROVIDER_NOT_RUNNING, ERROR_CLOUD_FILE_NETWORK_UNAVAILABLE};
    match status {
        CF_PROVIDER_STATUS_DISCONNECTED | CF_PROVIDER_STATUS_TERMINATED | CF_PROVIDER_STATUS_ERROR =>
            Err(io::Error::from_raw_os_error(ERROR_CLOUD_FILE_PROVIDER_NOT_RUNNING as i32)),
        s if s & CF_PROVIDER_STATUS_CONNECTIVITY_LOST != 0 => Err(io::Error::from_raw_os_error(ERROR_CLOUD_FILE_NETWORK_UNAVAILABLE as i32)),
        _ => Ok(()),
    }
}

// Read metadata without opening the data stream. A stale placeholder must
// never silently turn a failed rename into a download followed by deletion.
fn live_root(path: &Path) -> io::Result<Option<(u32,i64)>> {
    use std::os::windows::fs::MetadataExt;
    use windows_sys::Win32::Storage::CloudFilters::*;
    if fs::symlink_metadata(path)?.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT == 0 {
        return Ok(None);
    }
    let file = LocalPathState::open_metadata(path)?;
    if !cloud_handle(&file)? { return Ok(None); }
    let mut buffer = [0u64; 2048];
    let mut returned = 0u32;
    let hr = unsafe { CfGetSyncRootInfoByHandle(file.as_raw_handle(), CF_SYNC_ROOT_INFO_STANDARD,
        buffer.as_mut_ptr().cast(), std::mem::size_of_val(&buffer) as u32, &mut returned) };
    if hr < 0 {
        return Err(if (hr as u32) >> 16 == 0x8007 {
            io::Error::from_raw_os_error(hr & 0xffff)
        } else { io::Error::other("Nie można sprawdzić stanu połączenia z chmurą.") });
    }
    if returned < std::mem::offset_of!(CF_SYNC_ROOT_STANDARD_INFO, ProviderName) as u32 {
        return Err(io::Error::other("Brak pełnych informacji o stanie chmury."));
    }
    let info = unsafe { &*buffer.as_ptr().cast::<CF_SYNC_ROOT_STANDARD_INFO>() };
    check_status(info.ProviderStatus)?;
    Ok(Some((LocalPathState::read_handle(&file)?.volume,info.SyncRootFileId)))
}

pub(crate) fn check_destination(path: &Path) -> io::Result<()> {
    live_root(path.parent().ok_or_else(changed)?).map(|_| ())
}

pub(crate) fn route(roots: &cloud_folders::Snapshot, source: &Path, destination: &Path) -> io::Result<Route> {
    let dst = destination.parent().ok_or_else(changed)?;
    let left = roots.transfer_root(source);
    let right = roots.transfer_root(dst);
    let from = match live_root(source)? {
        None => source.parent().map(live_root).transpose()?.flatten(),
        root => root,
    };
    let to = live_root(dst)?;
    if left != right { return Ok(Route::Across); }
    match (from,to) {
        (Some(a),Some(b)) if a == b => Ok(Route::Within),
        (None,None) if left.is_none() => Ok(Route::Ordinary),
        (None,None) => Ok(Route::Within),
        _ => Ok(Route::Across),
    }
}

pub(crate) fn rename_vacant(source: &Path, target: &Path, cancel: &AtomicBool) -> io::Result<()> {
    let initial = LocalPathState::read(source)?;
    let parent = target.parent().ok_or_else(changed)?;
    let folder = LocalPathState::read(parent)?;
    retry_busy(cancel, || {
        if initial != LocalPathState::read(source)? || !folder.same_object(&LocalPathState::read(parent)?) {
            return Err(changed());
        }
        rename_new(source, target)
    })
}

pub(crate) fn verify_copy(
    before: &MoveSourceSnapshot, source: &Path, saved: &Path, cancel: &AtomicBool,
) -> io::Result<()> {
    crate::transfer_wait::interruptible(cancel, || verify_copy_contents(before, source, saved, cancel))
}

fn verify_copy_contents(
    before: &MoveSourceSnapshot, source: &Path, saved: &Path, cancel: &AtomicBool,
) -> io::Result<()> {
    // Check the final names, including the Keep Both suffix. Do not follow links
    // introduced after the snapshot. Sync acknowledgements can arrive later.
    let MoveSourceState::Local(items) = &before.0 else { return Err(changed()); };
    let mut left = vec![0u8; 256*1024];
    let mut right = vec![0u8; left.len()];
    let mut checked = Vec::new();
    for (relative, version) in items {
        if cancel.load(Ordering::Acquire) { return Err(io::ErrorKind::Interrupted.into()); }
        let (src,dst) = if relative.as_os_str().is_empty() {
            (source.to_path_buf(),saved.to_path_buf())
        } else { (source.join(relative), saved.join(relative)) };
        let open = |p: &Path| -> io::Result<_> {
            let file = LocalPathState::open_metadata(p)?;
            let info = attribute_tag(&file)?;
            if info.FileAttributes & FILE_ATTRIBUTE_REPARSE_POINT != 0 && !cloud_tag(info.ReparseTag) {
                return Err(io::Error::other("Nie można bezpiecznie porównać łącza w przenoszonym folderze."));
            }
            Ok((LocalPathState::read_handle(&file)?, file))
        };
        let (original, _guard) = open(&src)?;
        let (copy, _copy_guard) = open(&dst)?;
        if original != version.state || original.is_directory() != copy.is_directory() {
            return Err(changed());
        }
        if !copy.is_directory() {
            let read = |p: &Path| retry_busy(cancel, || fs::OpenOptions::new().read(true)
                .share_mode(FILE_SHARE_READ).open(p));
            let (mut a,mut b) = (read(&src)?,read(&dst)?);
            if LocalPathState::read_handle(&a)? != original || LocalPathState::read_handle(&b)? != copy
                || a.metadata()?.len()!=b.metadata()?.len() { return Err(changed()); }
            loop {
                if cancel.load(Ordering::Acquire) { return Err(io::ErrorKind::Interrupted.into()); }
                let n = a.read(&mut left)?;
                if n==0 { break; }
                b.read_exact(&mut right[..n])?;
                if left[..n] != right[..n] {
                    return Err(io::Error::other("Treść kopii różni się od oryginału."));
                }
            }
        }
        checked.push((dst,copy));
    }
    for (path,state) in checked {
        if cancel.load(Ordering::Acquire) { return Err(io::ErrorKind::Interrupted.into()); }
        if LocalPathState::read(&path)? != state { return Err(changed()); }
    }
    Ok(())
}

pub(crate) fn is_busy(e: &io::Error) -> bool {
    use windows_sys::Win32::Foundation::{ERROR_CLOUD_FILE_IN_USE, ERROR_LOCK_VIOLATION, ERROR_SHARING_VIOLATION};
    matches!(
        e.raw_os_error().map(|n| n as u32),
        Some(ERROR_SHARING_VIOLATION | ERROR_LOCK_VIOLATION | ERROR_CLOUD_FILE_IN_USE)
    )
}

pub(crate) fn retry_busy<T>(cancel: &AtomicBool, mut work: impl FnMut() -> io::Result<T>) -> io::Result<T> {
    for delay in [40, 80, 160, 240, 320, 0] {
        if cancel.load(Ordering::Acquire) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        match work() {
            Err(e) if is_busy(&e) && delay != 0 => std::thread::sleep(Duration::from_millis(delay)),
            result => return result,
        }
    }
    unreachable!()
}

fn prior_path(path: &Path, number: u32) -> io::Result<PathBuf> {
    let base = path.file_stem().ok_or_else(changed)?;
    let suffix = if number == 1 {
        " (poprzednia wersja)".into()
    } else {
        format!(" (poprzednia wersja {number})")
    };
    Ok(path.with_file_name(filename_with_suffix(base, &suffix, path.extension())?))
}

fn name(path: &Path) -> io::Result<&OsStr> {
    path.file_name().ok_or_else(changed)
}

// All mutable names below are in the same pinned directory. No replace flag is
// used, including during rollback. The original is never permanently deleted.
fn publish(
    source: &Path,
    destination: &Path,
    incoming: &LocalPathState,
    old: &LocalPathState,
    cancel: &AtomicBool,
    publish_new: impl FnOnce(&fs::File, &fs::File, &OsStr) -> io::Result<()>,
    recycle: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<Option<PathBuf>> {
    if !old.same_volume(incoming) || old.file_index == incoming.file_index {
        return Err(io::Error::other(
            "Źródło i cel muszą być różnymi plikami na tym samym dysku.",
        ));
    }
    let directory = destination.parent().ok_or_else(changed)?;
    let parent = LocalPathState::read(directory)?;
    let folder = retry_busy(cancel, || open_undo_parent(directory, &parent))?;
    let new_file = retry_busy(cancel, || lock_file(source, incoming))?;
    let previous = retry_busy(cancel, || lock_file(destination, old))?;
    let target_name = name(destination)?;
    let mut number = 1u32;
    let backup = loop {
        if cancel.load(Ordering::Acquire) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        let path = prior_path(destination, number)?;
        number = number.checked_add(1).ok_or_else(changed)?;
        if path_exists(&path)? {
            continue;
        }
        match rename_undo_handle(&previous, &folder, name(&path)?) {
            Ok(()) => break path,
            Err(e) if e.kind() == io::ErrorKind::AlreadyExists => continue,
            Err(e) => return Err(e),
        }
    };
    let saved = if cancel.load(Ordering::Acquire) {
        Err(io::Error::from(io::ErrorKind::Interrupted))
    } else {
        publish_new(&new_file, &folder, target_name)
    };
    if let Err(error) = saved {
        if let Err(restore) = rename_undo_handle(&previous, &folder, target_name) {
            return Err(io::Error::other(format!(
                "Nie zapisano nowej wersji. {error}. Poprzednia wersja jest w pliku {}. Nie można przywrócić nazwy. {restore}",
                backup.display()
            )));
        }
        return Err(error);
    }
    // Only the verified former destination may go to the Recycle Bin.
    drop(previous);
    let unchanged = LocalPathState::read(&backup).is_ok_and(|s| s == *old);
    if unchanged && recycle(&backup).is_ok() {
        Ok(None)
    } else {
        Ok(Some(backup))
    }
}

pub(super) fn replace(
    source: &Path,
    destination: &Path,
    incoming: &LocalPathState,
    old: &LocalPathState,
    progress: &mut ProgressReporter,
) -> io::Result<()> {
    let retained = publish(
        source,
        destination,
        incoming,
        old,
        &progress.cancel_flag,
        rename_undo_handle,
        |path| recycle_bin::RecycleBin::open()?.recycle(path),
    )?;
    if let Some(path) = retained {
        progress.retained_versions.push(path);
    }
    Ok(())
}

pub(crate) fn move_if_cloud(
    source: &Path,
    destination: &Path,
    counts: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<Option<OperationResult>> {
    use std::os::windows::fs::MetadataExt;
    if fs::symlink_metadata(source)?.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT == 0 {
        return Ok(None);
    }
    let incoming = LocalPathState::read(source)?;
    if !cloud_file(source, &incoming)? || !in_one_tree(source, destination) {
        return Ok(None);
    }
    let Some(directory) = destination.parent() else {
        return Ok(None);
    };
    let parent = LocalPathState::read(directory)?;
    if !parent.same_volume(&incoming) {
        return Ok(None);
    }
    let old = match LocalPathState::read(destination) {
        Ok(old) if old.kind == 0 || cloud_file(destination, &old)? => Some(old),
        Ok(_) => {
            return Err(io::Error::other(
                "Pod tą nazwą istnieje folder lub łącze. Wybierz inną nazwę pliku.",
            ));
        }
        Err(error) if error.kind() == io::ErrorKind::NotFound => None,
        Err(error) => return Err(error),
    };
    let result = move_checked(
        source,
        destination,
        counts,
        progress,
        incoming.clone(),
        parent,
        old.clone(),
    );
    if let Err(error) = &result
        && progress.total.files > 1
        && !progress.is_canceled()
        && LocalPathState::read(source).is_ok_and(|s| s == incoming)
        && match &old {
            Some(original) => LocalPathState::read(destination).is_ok_and(|s| s == *original),
            None => path_exists(destination).is_ok_and(|exists| !exists),
        }
    {
        let reason = reason(error);
        let message = format!("{}. {reason}", display_name(source));
        let (answer, replies) = mpsc::channel();
        if progress
            .sender
            .send(ProgressEvent::FileProblem { message, answer })
            .is_ok()
            && unsafe { PostMessageW(progress.notify_hwnd, WM_PROGRESS_EVENT, 0, 0) } != 0
        {
            while !progress.is_canceled() {
                match replies.recv_timeout(Duration::from_millis(100)) {
                    Ok(true) => return Ok(Some(OperationResult::Skipped)),
                    Ok(false) => return Ok(Some(OperationResult::Canceled)),
                    Err(mpsc::RecvTimeoutError::Disconnected) => break,
                    Err(mpsc::RecvTimeoutError::Timeout) => {}
                }
            }
        }
    }
    result.map(Some)
}

fn move_checked(
    source: &Path,
    destination: &Path,
    counts: ItemCounts,
    progress: &mut ProgressReporter,
    incoming: LocalPathState,
    parent: LocalPathState,
    old: Option<LocalPathState>,
) -> io::Result<OperationResult> {
    // Do not hand a failed cloud operation to the elevated copy/delete path.
    progress.replacement_requires_bin = true;
    let cancel = progress.cancel_flag.clone();
    let result = if let Some(old) = old {
        match progress.ask_local_conflict(destination, ConflictBackup::Cloud)? {
            ConflictChoice::Skip => return Ok(OperationResult::Skipped),
            ConflictChoice::Cancel => return Ok(OperationResult::Canceled),
            ConflictChoice::KeepBoth => {
                let folder = retry_busy(&cancel, || {
                    open_undo_parent(destination.parent().ok_or_else(changed)?, &parent)
                })?;
                let file = retry_busy(&cancel, || lock_file(source, &incoming))?;
                let Some(path) = numbered_copy_with(
                    source,
                    destination,
                    || progress.is_canceled(),
                    |path| rename_undo_handle(&file, &folder, name(path)?),
                )?
                else {
                    return Ok(OperationResult::Canceled);
                };
                progress.record_numbered_copy(&path);
                Ok(())
            }
            ConflictChoice::Replace => replace(source, destination, &incoming, &old, progress),
            ConflictChoice::Merge => Err(transfer_merge::unexpected_conflict_choice()),
        }
    } else {
        retry_busy(&cancel, || {
            if LocalPathState::read(source)? != incoming {
                return Err(changed());
            }
            rename_new(source, destination)
        })
    };
    result?;
    progress.add_counts(
        counts,
        "Przeniesiono plik.",
        Some(source),
        Some(destination),
    );
    Ok(OperationResult::Done)
}

#[cfg(test)]
mod tests {
    use super::*;
    struct Files {
        root: PathBuf,
        source: PathBuf,
        dest: PathBuf,
    }
    impl Files {
        fn new() -> Self {
            let root = unique_temp_file_path("AmigaFmTests", "cloud-move").unwrap();
            fs::create_dir(&root).unwrap();
            fs::create_dir(root.join("Rozmaite")).unwrap();
            let source = root.join("Piosenka żółta.m4a");
            let dest = root.join("Rozmaite").join(source.file_name().unwrap());
            fs::write(&source, b"new").unwrap();
            fs::write(&dest, b"old").unwrap();
            Self { root, source, dest }
        }
        fn states(&self) -> (LocalPathState, LocalPathState) {
            (
                LocalPathState::read(&self.source).unwrap(),
                LocalPathState::read(&self.dest).unwrap(),
            )
        }
        fn unchanged(&self) {
            assert_eq!(fs::read(&self.source).unwrap(), b"new");
            assert_eq!(fs::read(&self.dest).unwrap(), b"old");
        }
    }
    impl Drop for Files {
        fn drop(&mut self) {
            fs::remove_dir_all(&self.root).unwrap();
        }
    }

    #[test]
    #[ignore = "Wymaga dwóch lokalnych plików w tym samym katalogu synchronizacji. Tylko metadane."]
    fn read_only_cloud_pair() {
        let _cloud = visible_metadata();
        let source = PathBuf::from(std::env::var_os("AMIGA_TEST_CLOUD_SOURCE").unwrap());
        let target = PathBuf::from(std::env::var_os("AMIGA_TEST_CLOUD_TARGET").unwrap());
        let a = LocalPathState::read(&source).unwrap();
        let b = LocalPathState::read(&target).unwrap();
        assert!(cloud_file(&source, &a).unwrap() && cloud_file(&target, &b).unwrap());
        assert!(in_one_tree(&source, &target));
        assert!(a.same_volume(&b) && a.file_index != b.file_index);
        assert!(a.file_index != [0, 0] && b.file_index != [0, 0]);
        let dir = LocalPathState::open_metadata(target.parent().unwrap()).unwrap();
        let resolved = undo_parent_path(&dir).unwrap();
        assert!(
            LocalPathState::read(&resolved).unwrap() == LocalPathState::read_handle(&dir).unwrap()
        );
        assert_eq!(details(Some(&source), &target).len(), 2);
    }

    #[test]
    fn distinguishes_cloud_tags_from_links_and_volume_mounts() {
        for tag in [0x9000001a, 0x9000601a, 0x9000f01a] {
            assert!(cloud_tag(tag));
        }
        for tag in [0xa000000c, 0xa0000003, 0x9000601b, 0] {
            assert!(!cloud_tag(tag));
        }
        let f = Files::new();
        assert!(!in_one_tree(&f.source, &f.dest));
        let labels = details(Some(&f.source), &f.dest);
        assert!(labels[0].starts_with("Źródło, 3 "));
        assert!(labels[1].starts_with("W folderze docelowym, 3 "));
    }

    #[test]
    fn same_volume_replacement_preserves_identity_and_existing_backup_name() {
        let f = Files::new();
        let (source, old) = f.states();
        let occupied = prior_path(&f.dest, 1).unwrap();
        fs::write(&occupied, b"other").unwrap();
        let bin = f.root.join("test-bin");
        let retained = publish(
            &f.source,
            &f.dest,
            &source,
            &old,
            &AtomicBool::new(false),
            rename_undo_handle,
            |prior| rename_new(prior, &bin),
        )
        .unwrap();
        assert!(retained.is_none());
        assert!(!f.source.exists());
        // NTFS can reuse the previous destination's creation time on rename.
        assert!(source.same_renamed_version(&LocalPathState::read(&f.dest).unwrap()));
        assert!(old.same_renamed_version(&LocalPathState::read(&bin).unwrap()));
        assert_eq!(fs::read(&f.dest).unwrap(), b"new");
        assert_eq!(fs::read(bin).unwrap(), b"old");
        assert_eq!(fs::read(occupied).unwrap(), b"other");
    }

    #[test]
    fn unavailable_bin_retains_old_file_next_to_new_one() {
        let f = Files::new();
        let (source, old) = f.states();
        let backup = publish(
            &f.source,
            &f.dest,
            &source,
            &old,
            &AtomicBool::new(false),
            rename_undo_handle,
            |_| Err(io::Error::other("brak Kosza")),
        )
        .unwrap()
        .unwrap();
        assert_eq!(backup, prior_path(&f.dest, 1).unwrap());
        assert_eq!(fs::read(backup).unwrap(), b"old");
        assert_eq!(fs::read(&f.dest).unwrap(), b"new");
    }

    #[test]
    fn failed_move_rolls_back_without_deleting_source_or_old_version() {
        let f = Files::new();
        let (source, old) = f.states();
        let failed = publish(
            &f.source,
            &f.dest,
            &source,
            &old,
            &AtomicBool::new(false),
            |_, _, _| Err(io::Error::other("test")),
            |_| panic!("bin"),
        );
        assert!(failed.is_err());
        f.unchanged();
        assert_eq!(fs::read_dir(f.dest.parent().unwrap()).unwrap().count(), 1);
    }

    #[test]
    fn cancellation_and_target_changed_after_prompt_never_overwrite() {
        let f = Files::new();
        let (source, old) = f.states();
        let cancel = AtomicBool::new(true);
        assert!(
            publish(
                &f.source,
                &f.dest,
                &source,
                &old,
                &cancel,
                rename_undo_handle,
                |_| panic!()
            )
            .is_err()
        );
        f.unchanged();
        cancel.store(false, Ordering::Release);
        fs::rename(&f.dest, f.root.join("prior")).unwrap();
        fs::write(&f.dest, b"new occupant").unwrap();
        assert!(
            publish(
                &f.source,
                &f.dest,
                &source,
                &old,
                &cancel,
                rename_undo_handle,
                |_| panic!()
            )
            .is_err()
        );
        assert_eq!(fs::read(&f.dest).unwrap(), b"new occupant");
        assert_eq!(fs::read(&f.source).unwrap(), b"new");
    }

    #[test]
    fn race_while_publishing_keeps_all_three_files() {
        let f = Files::new();
        let (source, old) = f.states();
        let err = publish(
            &f.source,
            &f.dest,
            &source,
            &old,
            &AtomicBool::new(false),
            |handle, folder, name| {
                fs::write(&f.dest, b"third").unwrap();
                rename_undo_handle(handle, folder, name)
            },
            |_| panic!(),
        )
        .unwrap_err();
        assert!(err.to_string().contains("Poprzednia wersja"));
        assert_eq!(fs::read(&f.dest).unwrap(), b"third");
        assert_eq!(fs::read(&f.source).unwrap(), b"new");
        assert_eq!(fs::read(prior_path(&f.dest, 1).unwrap()).unwrap(), b"old");
    }

    #[test]
    fn clipboard_choices_and_next_files_in_same_batch() {
        for choice in [
            ConflictChoice::KeepBoth,
            ConflictChoice::Skip,
            ConflictChoice::Cancel,
        ] {
            let f = Files::new();
            let (source, old) = f.states();
            let parent = LocalPathState::read(f.dest.parent().unwrap()).unwrap();
            let (events, rx) = mpsc::channel();
            let (tx, answers) = mpsc::channel();
            tx.send(choice).unwrap();
            let mut progress = ProgressReporter::new(
                events,
                null_mut(),
                Arc::new(AtomicBool::new(false)),
                "przenoszenie",
                ItemCounts::default(),
                answers,
            );
            progress.local_transfer_source = Some(f.source.clone());
            let counts = summarize_path(&f.source).unwrap();
            let result = move_checked(
                &f.source,
                &f.dest,
                counts,
                &mut progress,
                source,
                parent.clone(),
                Some(old),
            )
            .unwrap();
            assert!(
                matches!(rx.try_recv(),Ok(ProgressEvent::Conflict { backup:ConflictBackup::Cloud, details, .. }) if details.len()==2)
            );
            if choice == ConflictChoice::KeepBoth {
                assert!(result == OperationResult::Done);
                assert_eq!(fs::read(&f.dest).unwrap(), b"old");
                assert!(!f.source.exists());
                assert_eq!(fs::read(&progress.numbered_copies[0]).unwrap(), b"new");
            } else {
                f.unchanged();
                if choice == ConflictChoice::Cancel {
                    assert!(result == OperationResult::Canceled);
                    continue;
                }
                assert!(result == OperationResult::Skipped);
            }
            for i in 1..=5 {
                let next = f.root.join(format!("plik {i}.flac"));
                fs::write(&next, b"rest").unwrap();
                let target = f.dest.with_file_name(next.file_name().unwrap());
                let state = LocalPathState::read(&next).unwrap();
                assert!(
                    move_checked(
                        &next,
                        &target,
                        counts,
                        &mut progress,
                        state.clone(),
                        parent.clone(),
                        None
                    )
                    .unwrap()
                        == OperationResult::Done
                );
                assert!(LocalPathState::read(&target).unwrap() == state);
                assert!(!next.exists());
            }
        }
    }

    #[test]
    #[ignore = "Tylko metadane odłączonego i aktywnego folderu wskazanego do próby"]
    fn read_only_provider_status() {
        let _visible = visible_metadata();
        let disconnected = PathBuf::from(std::env::var_os("AMIGA_DETACHED_ROOT").unwrap());
        let connected = PathBuf::from(std::env::var_os("AMIGA_ACTIVE_ROOT").unwrap());
        assert!(live_root(&connected).unwrap().is_some());
        let err=check_destination(&disconnected.join("test")).unwrap_err();
        assert!(reason(&err).contains("odłączony"), "{}", reason(&err));
        let snapshot=cloud_folders::Snapshot::default();
        assert!(route(&snapshot,&disconnected,&connected.join("test")).is_err());
    }

    #[test]
    fn cloud_status_and_bounded_retry() {
        for code in [362, 386, 388, 390, 391, 404, 426, 4350, 112] {
            let msg = reason(&io::Error::from_raw_os_error(code));
            assert!(!msg.contains("os error") && !msg.contains("0x"));
        }
        assert!(check_status(0).is_err());
        assert!(check_status(64).is_err());
        assert!(check_status(1).is_ok());
        let cancel=AtomicBool::new(false);
        let mut calls=0;
        let result=retry_busy(&cancel, || {
            calls+=1;
            cancel.store(true,Ordering::Release);
            Err::<(),_>(io::Error::from_raw_os_error(391))
        });
        assert_eq!(result.unwrap_err().kind(),io::ErrorKind::Interrupted);
        assert_eq!(calls,1);
    }

    #[test]
    fn cloud_copy_byte_comparison_rejects_equal_size_different_bytes_and_cancellation() {
        let f = Files::new();
        let before = MoveSourceSnapshot::capture(None,&f.source).unwrap();
        let cancel = AtomicBool::new(false);
        assert!(verify_copy(&before,&f.source,&f.dest,&cancel).is_err());
        f.unchanged();
        fs::write(&f.dest,b"new").unwrap();
        verify_copy(&before,&f.source,&f.dest,&cancel).unwrap();
        cancel.store(true, Ordering::Release);
        assert!(verify_copy(&before,&f.source,&f.dest,&cancel).is_err());
        assert!(f.source.exists());
    }

    #[test]
    fn briefly_locked_target_is_retried_and_continuous_lock_is_safe() {
        let f = Files::new();
        let (source, old) = f.states();
        let hold = || {
            fs::OpenOptions::new()
                .read(true)
                .share_mode(FILE_SHARE_READ)
                .open(&f.dest)
                .unwrap()
        };
        let blocker = hold();
        let fail = publish(
            &f.source,
            &f.dest,
            &source,
            &old,
            &AtomicBool::new(false),
            rename_undo_handle,
            |_| panic!(),
        );
        assert!(fail.as_ref().is_err_and(is_busy));
        f.unchanged();
        drop(blocker);
        let short = hold();
        let unlock = std::thread::spawn(move || {
            std::thread::sleep(Duration::from_millis(100));
            drop(short);
        });
        let bin = f.root.join("test-bin");
        publish(
            &f.source,
            &f.dest,
            &source,
            &old,
            &AtomicBool::new(false),
            rename_undo_handle,
            |p| rename_new(p, &bin),
        )
        .unwrap();
        unlock.join().unwrap();
        assert_eq!(fs::read(bin).unwrap(), b"old");
        assert_eq!(fs::read(&f.dest).unwrap(), b"new");
    }
}

//! When TEMP is on another volume, a staged directory inside the provider
//! can already be syncing (and locked) before the final rename. Reserve a
//! new root instead. Never merge with, overwrite or roll back a synced tree.
use super::*;

fn pin_directory(path: &Path) -> io::Result<(fs::File, LocalPathState)> {
    let file = fs::OpenOptions::new()
        .access_mode(FILE_READ_ATTRIBUTES)
        .share_mode(FILE_SHARE_READ | FILE_SHARE_WRITE)
        .custom_flags(FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT)
        .open(path)?;
    let state = LocalPathState::read_handle(&file)?;
    cloud_staging::check_parent(path, &state)?;
    Ok((file, state))
}

fn check_source(path: &Path) -> io::Result<LocalPathState> {
    let file = LocalPathState::open_metadata(path)?;
    let state = LocalPathState::read_handle(&file)?;
    if state.kind & FILE_ATTRIBUTE_REPARSE_POINT != 0 && !cloud_move::cloud_handle(&file)? {
        return Err(io::Error::other(
            "Folder zawiera łącze. Nie skopiowano jego zawartości.",
        ));
    }
    Ok(state)
}

fn check_cancel(progress: &ProgressReporter) -> io::Result<()> {
    if progress.is_canceled() {
        return Err(io::ErrorKind::Interrupted.into());
    }
    Ok(())
}

fn fill(source: &Path, target: &Path, progress: &mut ProgressReporter) -> io::Result<()> {
    check_cancel(progress)?;
    let (_input, original) = pin_directory(source)?;
    let (_output, created) = pin_directory(target)?;
    copy_directory_streams(source, target, Some(&progress.cancel_flag))?;
    progress.add_counts(
        ItemCounts {
            files: 0,
            directories: 1,
            bytes: 0,
        },
        "Utworzono folder w chmurze.",
        Some(source),
        Some(target),
    );
    let limited = lacks_streams(target);
    for entry in fs::read_dir(source)? {
        check_cancel(progress)?;
        let entry = entry?;
        let src = entry.path();
        let dst = target.join(entry.file_name());
        progress.failed = Some(src.clone());
        let info = check_source(&src)?;
        cloud_staging::check_parent(target, &created)?;
        if info.is_directory() {
            fs::create_dir(&dst)?;
            fill(&src, &dst, progress)?;
        } else {
            progress.update("Kopiowanie pliku do chmury.", Some(&src), Some(&dst));
            // CopyFileEx cancels via PROGRESS_CANCEL. FAIL_IF_EXISTS also
            // covers files arriving from another device during this copy.
            if limited {
                if unsafe { copy_file_with_progress(&src, &dst, &dst, progress)? }
                    != OperationResult::Done
                {
                    return Err(io::ErrorKind::Interrupted.into());
                }
            } else {
                copy_native_file(
                    &src,
                    &dst,
                    &progress.cancel_flag,
                    windows_sys::Win32::System::WindowsProgramming::COPY_FILE_FAIL_IF_EXISTS,
                )?;
                let len = fs::symlink_metadata(&src)?.len();
                if check_source(&src)? != info
                    || check_source(&dst)?.is_directory()
                    || fs::symlink_metadata(&dst)?.len() != len
                {
                    return Err(io::Error::other("Plik zmienił się podczas kopiowania."));
                }
                progress.add_counts(
                    ItemCounts {
                        files: 1,
                        directories: 0,
                        bytes: len,
                    },
                    "Skopiowano plik.",
                    Some(&src),
                    Some(&dst),
                );
            }
        }
        progress.failed = None;
    }
    check_cancel(progress)?;
    cloud_staging::check_parent(source, &original)?;
    cloud_staging::check_parent(target, &created)
}

pub(super) fn publish(
    source: &Path,
    destination: &Path,
    parent: &LocalPathState,
    keep_both: bool,
    progress: &mut ProgressReporter,
) -> io::Result<(OperationResult, Option<LocalPublication>)> {
    let dir = destination
        .parent()
        .ok_or_else(|| io::Error::other("Brak folderu docelowego."))?;
    let (_parent, _) = pin_directory(dir)?;
    cloud_staging::check_parent(dir, parent)?;
    cloud_move::check_destination(destination)?;
    let input = check_source(source)?;
    if !input.is_directory()
        || dir.ancestors().any(|a| {
            LocalPathState::read(a).is_ok_and(|s| directory_publish::still_same(&input, &s))
        })
    {
        return Err(io::Error::other(
            "Nie można skopiować folderu do jego wnętrza.",
        ));
    }
    if progress.is_canceled() {
        return Ok((OperationResult::Canceled, None));
    }
    let saved = if keep_both {
        let Some(p) = numbered_copy_with(
            source,
            destination,
            || progress.is_canceled(),
            |candidate| fs::create_dir(candidate),
        )?
        else {
            return Ok((OperationResult::Canceled, None));
        };
        p
    } else {
        fs::create_dir(destination)?;
        destination.to_owned()
    };
    let result = progress.publish_copy(|progress| {
        fill(source, &saved, progress)?;
        cloud_staging::check_parent(dir, parent)?;
        Ok(OperationResult::Done)
    });
    if let Err(error) = result {
        progress.partial_move_destination = Some(saved);
        let reason = if error.kind() == io::ErrorKind::Interrupted {
            "Przerwano kopiowanie.".to_string()
        } else {
            cloud_move::reason(&error)
        };
        return Err(io::Error::other(format!(
            "{reason} Folder docelowy może być niepełny. Oryginał pozostał na miejscu."
        )));
    }
    if keep_both {
        progress.record_numbered_copy(&saved);
    }
    // A provider can add unrelated children before a snapshot. Do not
    // register an undo that might subsequently remove those children.
    Ok((OperationResult::Done, None))
}

#[cfg(test)]
mod tests {
    use super::super::tests::keep_both_progress;
    use super::*;

    fn direct_tree_fixture(
        parent: &Path,
        provider: cloud_folders::Provider,
    ) -> (ProgressReporter, Receiver<ProgressEvent>) {
        let (mut progress, events) = keep_both_progress();
        progress.transfer_roots =
            cloud_folders::Snapshot::registered_fixture(provider, parent.to_owned());
        // Simulate an unusable TEMP without mutating process environment.
        progress
            .transfer_roots
            .register_test_root(cloud_folders::Provider::Dropbox, std::env::temp_dir());
        (progress, events)
    }

    #[test]
    fn cloud_tree_direct_reserves_root_and_keeps_both_without_merging() {
        for provider in cloud_folders::Provider::ALL {
            let home = tempfile::tempdir().unwrap();
            let source = home.path().join("input");
            let parent = home.path().join("sync");
            let dest = parent.join("folder");
            fs::create_dir_all(source.join("Łódź")).unwrap();
            fs::write(source.join("Łódź").join("new.txt"), b"new").unwrap();
            fs::create_dir_all(&dest).unwrap();
            fs::write(dest.join("old.txt"), b"old").unwrap();
            let (mut progress, _events) = direct_tree_fixture(&parent, provider);
            let result = unsafe {
                stage_from_source(
                    Some(&source),
                    &dest,
                    &mut progress,
                    LocalCopyMode::Ask,
                    |_, _| panic!("must not stage in a sync root"),
                )
            }
            .unwrap();
            assert!(result.0 == OperationResult::Done);
            let saved = parent.join("folder (2)");
            assert_eq!(progress.numbered_copies, vec![saved.clone()]);
            assert_eq!(
                fs::read(saved.join("Łódź").join("new.txt")).unwrap(),
                b"new"
            );
            assert_eq!(fs::read(dest.join("old.txt")).unwrap(), b"old");
            assert_eq!(fs::read_dir(&dest).unwrap().count(), 1);
            assert_eq!(fs::read_dir(&parent).unwrap().count(), 2);
            assert_eq!(progress.processed.files, 1);
            assert_eq!(progress.processed.directories, 2);
        }
    }

    #[test]
    fn cloud_tree_direct_honors_cancel_parent_change_and_late_files() {
        let home = tempfile::tempdir().unwrap();
        let source = home.path().join("input");
        let parent = home.path().join("sync");
        let dest = parent.join("folder");
        fs::create_dir(&source).unwrap();
        fs::write(source.join("item"), b"source").unwrap();
        fs::create_dir(&parent).unwrap();
        let anchor = LocalPathState::read(&parent).unwrap();
        let (mut progress, _events) = keep_both_progress();
        progress.cancel_flag.store(true, Ordering::Relaxed);
        assert!(
            cloud_tree::publish(&source, &dest, &anchor, false, &mut progress)
                .unwrap()
                .0
                == OperationResult::Canceled
        );
        assert!(!dest.exists());
        progress.cancel_flag.store(false, Ordering::Relaxed);
        fs::rename(&parent, home.path().join("other")).unwrap();
        fs::create_dir(&parent).unwrap();
        assert!(cloud_tree::publish(&source, &dest, &anchor, false, &mut progress).is_err());
        assert!(!dest.exists());
        let anchor = LocalPathState::read(&parent).unwrap();
        fs::create_dir(&dest).unwrap();
        fs::write(dest.join("item"), b"other").unwrap();
        assert!(cloud_tree::publish(&source, &dest, &anchor, false, &mut progress).is_err());
        assert!(cloud_tree::fill(&source, &dest, &mut progress).is_err());
        assert_eq!(fs::read(dest.join("item")).unwrap(), b"other");
        assert_eq!(fs::read(source.join("item")).unwrap(), b"source");
    }

    #[test]
    fn cloud_tree_direct_locked_input_stops_move_without_admin_retry() {
        let home = tempfile::tempdir().unwrap();
        let source = home.path().join("input");
        let parent = home.path().join("sync");
        let dest = parent.join("folder");
        fs::create_dir(&source).unwrap();
        fs::create_dir(&parent).unwrap();
        fs::write(source.join("locked"), b"original").unwrap();
        let (mut progress, _events) =
            direct_tree_fixture(&parent, cloud_folders::Provider::ICloudDrive);
        let counts = summarize_path(&source).unwrap();
        let guard = fs::OpenOptions::new()
            .read(true)
            .share_mode(0)
            .open(source.join("locked"))
            .unwrap();
        let result = unsafe { move_item(&source, &dest, counts, &mut progress, None) };
        assert!(result.is_err());
        assert!(progress.replacement_requires_bin);
        drop(guard);
        assert_eq!(fs::read(source.join("locked")).unwrap(), b"original");
        assert_eq!(progress.processed.files, 0);
    }

    fn exercise_cloud_tree(parent: &Path) {
        let home = tempfile::tempdir().unwrap();
        let source = home.path().join("input");
        fs::create_dir_all(source.join("Łódź")).unwrap();
        fs::create_dir(source.join("empty")).unwrap();
        for n in 0..16u8 {
            fs::write(source.join("Łódź").join(format!("{n}.txt")), [n; 4096]).unwrap();
        }
        let (mut progress, _events) = keep_both_progress();
        progress.transfer_roots = cloud_folders::Snapshot::registered_fixture(
            cloud_folders::Provider::ICloudDrive,
            parent.to_owned(),
        );
        let counts = summarize_path(&source).unwrap();
        let dest = parent.join("copy");
        assert!(
            unsafe { copy_item(&source, &dest, parent, counts, &mut progress) }
                .unwrap()
                .0
                == OperationResult::Done
        );
        assert!(source.exists());
        let moved = parent.join("move");
        assert!(
            unsafe { move_item(&source, &moved, counts, &mut progress, Some(&mut None)) }.unwrap()
                == OperationResult::Done
        );
        assert!(!source.exists());
        for path in [dest, moved] {
            assert!(path.join("empty").is_dir());
            for n in 0..16u8 {
                assert_eq!(
                    fs::read(path.join("Łódź").join(format!("{n}.txt"))).unwrap(),
                    [n; 4096]
                );
            }
        }
        assert_eq!(fs::read_dir(parent).unwrap().count(), 2);
    }

    #[test]
    #[ignore = "opt-in: dedicated empty test folder on a different cloud volume"]
    fn cloud_tree_live_cross_volume() {
        let _visible = cloud_move::visible_metadata();
        let parent = PathBuf::from(std::env::var_os("AMIGAFM_CLOUD_TEST_FOLDER").unwrap());
        assert!(
            parent.is_absolute()
                && parent
                    .file_name()
                    .unwrap()
                    .to_string_lossy()
                    .starts_with("AmigaFM-test-")
        );
        assert_eq!(fs::read_dir(&parent).unwrap().count(), 0);
        assert!(
            !LocalPathState::read(&parent)
                .unwrap()
                .same_volume(&LocalPathState::read(&std::env::temp_dir()).unwrap())
        );
        exercise_cloud_tree(&parent);
    }
}

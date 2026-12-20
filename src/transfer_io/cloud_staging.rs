//! Build incoming trees outside the sync provider when a same-volume
//! private temporary directory is available. The final rename stays no-replace.
use super::*;

pub(super) fn cloud_parent(roots: &cloud_folders::Snapshot, parent: &Path) -> bool {
    roots.transfer_root(parent).is_some()
        || LocalPathState::open_metadata(parent)
            .is_ok_and(|f| cloud_move::cloud_handle(&f).unwrap_or(false))
}

fn allowed(
    candidate: &Path,
    roots: &cloud_folders::Snapshot,
    source: &Path,
    destination: &Path,
    parent: &LocalPathState,
) -> bool {
    if !candidate.is_absolute() || roots.transfer_root(candidate).is_some() {
        return false;
    }
    // Never stage inside the input tree or a junction. Compare actual file
    // IDs as well as paths, so that a short name cannot cause recursion.
    let Ok(input) = LocalPathState::read(source) else {
        return false;
    };
    if input.file_index == [0, 0] {
        return false;
    }
    for p in candidate.ancestors() {
        if cloud_folders::same_path(p, source) || cloud_folders::same_path(p, destination) {
            return false;
        }
        let Ok(d) = LocalPathState::read(p) else {
            return false;
        };
        if !d.is_directory()
            || !d.supports_undo()
            || !d.same_volume(parent)
            || (d.same_volume(&input) && d.file_index == input.file_index)
        {
            return false;
        }
    }
    true
}

pub(super) fn prepare(
    source: &Path,
    destination: &Path,
    roots: &cloud_folders::Snapshot,
    parent: &LocalPathState,
) -> Option<LocalStage> {
    let candidate = std::env::temp_dir();
    if !allowed(&candidate, roots, source, destination, parent) {
        return None;
    }
    let dir = tempfile::Builder::new()
        .prefix("AmigaFM-copy-")
        .tempdir_in(&candidate)
        .ok()?;
    let identity = LocalPathState::read(dir.path()).ok()?;
    if !identity.is_directory() || !identity.supports_undo() || !identity.same_volume(parent) {
        return None;
    }
    Some(LocalStage {
        directory: dir.keep(),
        identity: Some(identity),
        retain_previous: false,
    })
}

pub(super) fn check_parent(parent: &Path, expected: &LocalPathState) -> io::Result<()> {
    let current = LocalPathState::read(parent)?;
    if !super::directory_publish::still_same(expected, &current)
        || (current.kind & FILE_ATTRIBUTE_REPARSE_POINT != 0
            && !cloud_move::cloud_handle(&LocalPathState::open_metadata(parent)?)?)
    {
        return Err(io::Error::other(
            "Folder docelowy zmienił się podczas kopiowania. Nie nadpisano danych.",
        ));
    }
    Ok(())
}

pub(super) fn publication_error(error: io::Error, cloud: bool) -> io::Error {
    if cloud && (error.raw_os_error() == Some(5) || cloud_move::is_busy(&error)) {
        // Do not turn a sharing failure into an elevated second copy.
        return io::Error::other(
            "Windows nie pozwolił nadać kopii końcowej nazwy w chmurze. Sprawdź synchronizację i uprawnienia folderu. Nie ponowiono kopiowania z uprawnieniami administratora.",
        );
    }
    error
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn temporary_folder_must_not_live_under_source_or_another_provider() {
        let p = tempfile::tempdir().unwrap();
        let temp = p.path().join("temp");
        fs::create_dir(&temp).unwrap();
        let target = p.path().join("dest");
        let parent = LocalPathState::read(p.path()).unwrap();
        assert!(!allowed(
            &temp,
            &Default::default(),
            p.path(),
            &target,
            &parent
        ));
        let roots = cloud_folders::Snapshot::registered_fixture(
            cloud_folders::Provider::Dropbox,
            temp.clone(),
        );
        assert!(!allowed(&temp, &roots, p.path(), &target, &parent));
    }

    #[test]
    fn cloud_publish_denial_does_not_start_a_second_copy_as_admin() {
        for code in [5, 32, 33] {
            let e = publication_error(io::Error::from_raw_os_error(code), true);
            assert!(!is_permission_denied_message(&e.to_string()));
            assert!(e.to_string().contains("synchronizację"));
        }
        assert_eq!(
            publication_error(io::Error::from_raw_os_error(5), false).raw_os_error(),
            Some(5)
        );
        assert_eq!(
            publication_error(io::Error::from_raw_os_error(183), true).raw_os_error(),
            Some(183)
        );
    }
}

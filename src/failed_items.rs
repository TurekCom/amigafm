//! Names the file behind an error and lists the items that an operation left out.
use super::*;

/// The selected item, followed by the entry inside it that caused the error.
pub(super) fn label(item: &Path, failed: Option<&Path>) -> String {
    let name = display_name(item);
    if let Some(target) = failed.filter(|path| path.is_absolute() && !path.starts_with(item)) {
        return format!("{name}, plik docelowy {}", target.display());
    }
    let Some((path, inside)) = failed.and_then(|path| Some((path, path.strip_prefix(item).ok()?)))
        .filter(|(_, inside)| !inside.as_os_str().is_empty()) else { return name; };
    // A server path has no drive, so it must not be looked up on the local disk.
    let kind = match path.is_absolute().then(|| fs::symlink_metadata(path)) {
        Some(Ok(metadata)) if metadata.is_dir() => "folder",
        Some(Ok(_)) => "plik",
        _ => "element",
    };
    format!("{name}, {kind} {}", inside.display())
}

pub(super) fn describe(item: &Path, failed: Option<&Path>, error: &io::Error) -> String {
    format!("{}. {}", label(item, failed), transfer_io::cloud_move::reason(error))
}

pub(super) fn summary(problems: &[String]) -> String {
    const SPOKEN: usize = 3;
    let mut text = format!("Z powodu błędu pominięto {}. {}", pluralized_elements(problems.len()),
        problems[..problems.len().min(SPOKEN)].join(" "));
    if problems.len() > SPOKEN {
        text.push_str(&format!(" Pozostałe pominięte: {}.", problems.len() - SPOKEN));
    }
    text
}

impl ProgressReporter {
    /// Called on the way out of nested folders, so the first path is the exact one.
    pub(super) fn note_failure(&mut self, path: &Path) {
        self.failed.get_or_insert_with(|| path.to_path_buf());
    }

    /// The replaced file is in use, not the copied one.
    pub(super) fn note_busy_target(&mut self, error: &io::Error, target: &Path) {
        if transfer_io::cloud_move::is_busy(error) {
            self.note_failure(target);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_failed_copy_names_the_file_inside_the_folder() {
        use std::os::windows::fs::OpenOptionsExt;

        let root = unique_temp_file_path("AmigaFmTests", "failed-name").unwrap();
        let source = root.join("Dokumenty");
        fs::create_dir_all(source.join("Umowy")).unwrap();
        fs::write(source.join("a.txt"), b"a").unwrap();
        let locked = source.join("Umowy").join("zajęty.docx");
        fs::write(&locked, b"b").unwrap();
        let handle = fs::OpenOptions::new().read(true).share_mode(0).open(&locked).unwrap();
        let (events, _receiver) = mpsc::channel();
        let (_answer, answers) = mpsc::channel();
        let mut progress = ProgressReporter::new(events, null_mut(), Arc::new(AtomicBool::new(false)),
            "kopiowanie", ItemCounts::default(), answers);
        let counts = summarize_path(&source).unwrap();
        let error = unsafe { copy_item(&source, &root.join("Kopia"), &root, counts, &mut progress) }.err().unwrap();
        assert!(transfer_io::cloud_move::is_busy(&error));
        assert_eq!(progress.failed.as_deref(), Some(locked.as_path()));
        assert!(describe(&source, progress.failed.as_deref(), &error)
            .starts_with("Dokumenty, plik Umowy\\zajęty.docx. Plik jest używany."));

        assert!(label(Path::new("/dane/Umowy"), Some(Path::new("/dane/Umowy/a.txt"))).starts_with("Umowy, element a.txt"));

        let mut failed = None;
        assert!(copy_local_item(&source, &root.join("Druga"), None, &mut failed).is_err());
        assert_eq!(failed, Some(locked.clone()));

        let mut deleted = PermanentDeletion::default();
        assert!(delete_local_path(&source, &mut None, &mut deleted).is_err());
        assert_eq!(deleted.failed, Some(locked.clone()));
        drop(handle);
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn the_summary_names_the_first_items_and_counts_the_rest() {
        let problems: Vec<_> = (1..=5).map(|n| format!("{n}.txt. Plik jest używany.")).collect();
        assert_eq!(summary(&problems[..1]), "Z powodu błędu pominięto 1 element. 1.txt. Plik jest używany.");
        assert!(summary(&problems).ends_with("3.txt. Plik jest używany. Pozostałe pominięte: 2."));
    }
}

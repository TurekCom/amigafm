//! Compares the counted size with the free space before a long copy starts.
use super::*;
use transfer_io::LocalPathState;

#[derive(Debug, PartialEq, Eq)]
struct Shortage {
    needed: u64,
    free: u64,
}

/// Replaced versions do not count as free space, because they stay on the disk until
/// the new ones are complete. An unknown amount of free space means no shortage.
fn shortage(needed: u64, free: Option<u64>) -> Option<Shortage> {
    free.filter(|free| needed > *free).map(|free| Shortage { needed, free })
}

fn free_bytes(directory: &Path) -> Option<u64> {
    use windows_sys::Win32::Storage::FileSystem::GetDiskFreeSpaceExW;

    let mut free = 0;
    let done = unsafe { GetDiskFreeSpaceExW(path_wide(directory).as_ptr(), &mut free, null_mut(), null_mut()) };
    (done != 0).then_some(free)
}

/// A move within one volume only changes names, unless the name of a file is taken and a full copy may be needed.
fn needs_space(source: &Path, directory: &Path) -> bool {
    let read = |path: &Path| LocalPathState::read(&fs::canonicalize(path).ok()?).ok();
    let same_volume = source.parent().and_then(read).zip(read(directory))
        .is_some_and(|(from, to)| from.same_volume(&to))
        // A mounted volume has its own folder entry on the parent volume.
        && LocalPathState::read(source).ok().zip(source.parent().and_then(read))
            .is_some_and(|(item, parent)| item.same_volume(&parent));
    if !same_volume {
        return true;
    }
    let Some(name) = source.file_name() else { return true; };
    let target = directory.join(name);
    // Joining folders on one volume also changes only names.
    let is_folder = |path: &Path| transfer_merge::is_folder(path).unwrap_or(false);
    !(is_folder(source) && is_folder(&target)) && !matches!(transfer_io::path_exists(&target), Ok(false))
}

fn needed_bytes(items: &[(PathBuf, u64)], directory: &Path, rename_when_possible: bool) -> u64 {
    items.iter()
        .filter(|(path, bytes)| *bytes > 0 && !(rename_when_possible && !needs_space(path, directory)))
        .fold(0, |sum, (_, bytes)| sum.saturating_add(*bytes))
}

impl AppState {
    /// Returns false when the user gives up after hearing how much space is missing.
    pub(super) unsafe fn confirm_free_space(
        &mut self,
        items: &[(PathBuf, ItemCounts, bool)],
        directory: &Path,
        local_move: bool,
    ) -> bool {
        let items: Vec<_> = items.iter().map(|(path, counts, _)| (path.clone(), counts.bytes)).collect();
        let folder = directory.to_path_buf();
        let missing = match run_read_only_worker(
            self.hwnd,
            "Sprawdzanie wolnego miejsca",
            vec![directory.display().to_string()],
            &self.nvda,
            move |_| {
                let needed = needed_bytes(&items, &folder, local_move);
                shortage(needed, (needed > 0).then(|| free_bytes(&folder)).flatten())
            },
        ) {
            Ok(Some(missing)) => missing,
            Ok(None) => return false,
            Err(error) => {
                self.report_error(error);
                return false;
            }
        };
        let Some(missing) = missing else { return true; };
        let accepted = show_choice_prompt(
            self.hwnd,
            "Za mało miejsca na dysku",
            shortage_lines(&missing, directory),
            vec![
                DialogButton { id: ID_DIALOG_OK, label: "&Kontynuuj mimo to", is_default: false },
                DialogButton { id: ID_DIALOG_CANCEL, label: "&Anuluj", is_default: true },
            ],
            Some(&self.nvda),
        ) == ID_DIALOG_OK;
        if !accepted {
            self.notify("anulowano");
        }
        accepted
    }
}

fn shortage_lines(missing: &Shortage, directory: &Path) -> Vec<String> {
    let size = |bytes| format_bytes(bytes).replace('.', ",");
    vec![
        format!("W miejscu docelowym brakuje {}.", size(missing.needed - missing.free)),
        format!("Potrzeba {}, wolne {}.", size(missing.needed), size(missing.free)),
        format!("Cel: {}", directory.display()),
        "Obliczenie może być zawyżone, na przykład gdy część plików zostanie pominięta.".to_owned(),
    ]
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_a_known_lack_of_space_is_reported() {
        const GB: u64 = 1 << 30;
        assert_eq!(shortage(20 * GB, None), None);
        assert_eq!(shortage(8 * GB, Some(8 * GB)), None);
        let missing = shortage(20 * GB, Some(8 * GB)).unwrap();
        let lines = shortage_lines(&missing, Path::new("E:\\"));
        assert_eq!(lines[0], "W miejscu docelowym brakuje 12,0 GB.");
        assert_eq!(lines[1], "Potrzeba 20,0 GB, wolne 8,0 GB.");
        assert!(free_bytes(&std::env::temp_dir()).is_some_and(|free| free > 0));
        assert_eq!(free_bytes(&std::env::temp_dir().join("brak-takiego-folderu")), None);
    }

    #[test]
    fn a_move_on_one_volume_needs_space_only_for_a_taken_name() {
        let root = unique_temp_file_path("AmigaFmTests", "free-space").unwrap();
        let (from, to) = (root.join("Źródło"), root.join("Cel"));
        for folder in [from.join("Folder"), to.join("Folder")] {
            fs::create_dir_all(folder).unwrap();
        }
        for file in [from.join("nowy"), from.join("zajęty"), to.join("zajęty")] {
            fs::write(file, b"1").unwrap();
        }
        let items = [("nowy", 1), ("zajęty", 10), ("Folder", 100)].map(|(name, bytes)| (from.join(name), bytes));
        assert_eq!(needed_bytes(&items, &to, true), 10);
        assert_eq!(needed_bytes(&items, &to, false), 111);
        assert_eq!(needed_bytes(&[(from.join("nowy"), u64::MAX), (from.join("zajęty"), 2)], &to, false), u64::MAX);
        fs::remove_dir_all(root).unwrap();
    }
}

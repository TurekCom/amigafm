//! Finishes a local copy or move with administrator rights.
//! The user answers every conflict before the elevated process starts. That process gets
//! a list of single entries, joins no folders by itself and never replaces anything
//! without an explicit choice.
use super::*;
use transfer_io::LocalPathState;
use transfer_merge::MergeState;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub(super) enum Choice {
    /// The name was free or the question could not be asked. A taken name is an error.
    New,
    Replace,
    KeepBoth,
    /// Removes a source folder after everything in it was moved.
    RemoveEmptySource,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub(super) struct Item {
    pub(super) source: PathBuf,
    pub(super) destination: PathBuf,
    pub(super) choice: Choice,
    /// The version that the user agreed to replace.
    #[serde(default)]
    pub(super) expected: Option<LocalPathState>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum Plan {
    Complete,
    Partial,
    Skipped,
    Canceled,
}

type Ask<'a> = dyn FnMut(&Path, &Path, ConflictBackup) -> ConflictChoice + 'a;

/// One entry of the folders that are left to transfer, as it was before any question.
pub(super) struct Entry {
    pub(super) source: PathBuf,
    destination: PathBuf,
    state: EntryState,
    children: Vec<Entry>,
}

enum EntryState {
    /// Transferred, or left out by the user or because of a problem.
    Settled(bool),
    Free,
    Taken(ConflictBackup, Option<LocalPathState>),
}

/// Reads one selected item, including the rest of a joined folder.
pub(super) fn scan(source: &Path, destination: &Path, state: &MergeState, canceled: &AtomicBool) -> io::Result<Entry> {
    if canceled.load(Ordering::Relaxed) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    let mut children = Vec::new();
    let found = if transfer_merge::is_folder(source)? && transfer_merge::is_folder(destination)? {
        transfer_merge::check_different_folders(source, destination)?;
        for child in fs::read_dir(source)? {
            let child = child?.path();
            let target = destination.join(child.file_name().unwrap_or_default());
            let settled = state.settled.get(&child).copied().or_else(|| state.problems.contains_key(&child).then_some(false));
            children.push(match settled {
                Some(done) => Entry { source: child, destination: target, state: EntryState::Settled(done), children: Vec::new() },
                None => scan(&child, &target, state, canceled)?,
            });
        }
        EntryState::Taken(ConflictBackup::Merge, None)
    } else if !transfer_io::path_exists(destination)? {
        EntryState::Free
    } else if local_path_is_directory(destination) {
        EntryState::Taken(ConflictBackup::Folder, None)
    } else {
        EntryState::Taken(ConflictBackup::Permanent, Some(LocalPathState::read(destination)?))
    };
    Ok(Entry { source: source.to_path_buf(), destination: destination.to_path_buf(), state: found, children })
}

/// Asks about the open conflicts and lists what the elevated process has to do.
pub(super) fn plan(entry: &Entry, approved: bool, move_mode: bool, ask: &mut Ask, items: &mut Vec<Item>) -> io::Result<Plan> {
    let mut add = |choice, expected: Option<&LocalPathState>| items.push(Item {
        source: entry.source.clone(), destination: entry.destination.clone(), choice, expected: expected.cloned(),
    });
    let (backup, expected) = match &entry.state {
        EntryState::Settled(done) => return Ok(if *done { Plan::Complete } else { Plan::Partial }),
        EntryState::Free => { add(Choice::New, None); return Ok(Plan::Complete); }
        EntryState::Taken(backup, expected) => (*backup, expected.as_ref()),
    };
    let choice = if approved && backup == ConflictBackup::Merge {
        ConflictChoice::Merge
    } else {
        ask(&entry.source, &entry.destination, backup)
    };
    match choice {
        ConflictChoice::Merge if backup == ConflictBackup::Merge => {}
        ConflictChoice::KeepBoth => { add(Choice::KeepBoth, None); return Ok(Plan::Complete); }
        ConflictChoice::Replace if backup == ConflictBackup::Permanent => { add(Choice::Replace, expected); return Ok(Plan::Complete); }
        ConflictChoice::Skip => return Ok(Plan::Skipped),
        ConflictChoice::Cancel => return Ok(Plan::Canceled),
        ConflictChoice::Merge | ConflictChoice::Replace => return Err(transfer_merge::unexpected_conflict_choice()),
    }
    let mut result = Plan::Complete;
    for child in &entry.children {
        match plan(child, true, move_mode, ask, items)? {
            Plan::Complete => {}
            Plan::Partial | Plan::Skipped => result = Plan::Partial,
            Plan::Canceled => return Ok(Plan::Canceled),
        }
    }
    if move_mode && result == Plan::Complete {
        items.push(Item {
            source: entry.source.clone(), destination: entry.destination.clone(), choice: Choice::RemoveEmptySource, expected: None,
        });
    }
    Ok(result)
}

/// What the elevated process really did for each selected item.
pub(super) struct Finished {
    pub(super) targets: Vec<(PathBuf, Plan)>,
    pub(super) done: Vec<(PathBuf, PathBuf)>,
    pub(super) renamed_copies: Vec<String>,
    pub(super) error: Option<io::Error>,
}

impl Finished {
    pub(super) fn new(
        plans: Vec<(PathBuf, Plan, std::ops::Range<usize>)>,
        items: &[Item],
        done: Vec<(PathBuf, PathBuf)>,
        error: Option<io::Error>,
    ) -> Self {
        let confirmed: HashSet<_> = done.iter().map(|(source, _)| source).collect();
        let targets = plans.into_iter().filter_map(|(target, plan, range)| {
            let missing = items[range.clone()].iter().filter(|item| !confirmed.contains(&item.source)).count();
            // An item that was not even started stays among the unfinished ones.
            if missing == range.len() && missing > 0 { return None; }
            Some((target, if missing > 0 { Plan::Partial } else { plan }))
        }).collect();
        let planned: HashSet<_> = items.iter().map(|item| &item.destination).collect();
        let renamed_copies = done.iter().filter(|(_, saved)| !planned.contains(saved)).map(|(_, saved)| display_name(saved)).collect();
        Self { targets, done, renamed_copies, error }
    }
}

/// Runs in the elevated process. `done` receives each source with the path of its saved copy.
pub(super) fn run(items: Vec<Item>, move_mode: bool, done: &mut Vec<(PathBuf, PathBuf)>) -> io::Result<()> {
    let mut problems = Vec::new();
    for item in items {
        let mut failed = None;
        match transfer(&item, move_mode, &mut failed) {
            Ok(saved) => done.push((item.source, saved)),
            // A consequence of an earlier problem, which is reported anyway.
            Err(error) if error.kind() == io::ErrorKind::DirectoryNotEmpty && !problems.is_empty() => {}
            Err(error) => {
                problems.push(failed_items::describe(&item.source, failed.as_deref(), &error));
                if error.kind() != io::ErrorKind::AlreadyExists && !transfer_io::cloud_move::is_busy(&error) {
                    break;
                }
            }
        }
    }
    if problems.is_empty() { Ok(()) } else { Err(io::Error::other(problems.join(" "))) }
}

fn transfer(item: &Item, move_mode: bool, failed: &mut Option<PathBuf>) -> io::Result<PathBuf> {
    let Item { source, destination, choice, expected } = item;
    if *choice == Choice::RemoveEmptySource {
        remove_empty_local_dir(source, &fs::symlink_metadata(source)?)?;
        return Ok(destination.clone());
    }
    let folder = destination.parent().ok_or_else(|| io::Error::other("Brak folderu docelowego"))?;
    transfer_io::validate_local_destination(source, folder).map_err(io::Error::other)?;
    if move_mode && !transfer_io::path_exists(destination)? && transfer_io::rename_new(source, destination).is_ok() {
        return Ok(destination.clone());
    }
    let before = if move_mode { Some(transfer_io::MoveSourceSnapshot::capture(None, source)?) } else { None };
    let mut copied = false;
    let saved = transfer_io::stage_elevated_item(destination, *choice, expected.as_ref(), |staged| {
        copy_local_item(source, staged, None, failed)?;
        copied = true;
        Ok(())
    });
    if copied && saved.as_ref().is_err_and(transfer_io::cloud_move::is_busy) {
        *failed = Some(destination.clone());
    }
    let saved = saved?;
    if let Some(before) = before {
        remove_local_source_after_copy(source, &before, &AtomicBool::new(false))?;
    }
    Ok(saved)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn write(path: PathBuf, text: &str) {
        fs::create_dir_all(path.parent().unwrap()).unwrap();
        fs::write(path, text).unwrap();
    }

    fn text(path: PathBuf) -> String {
        fs::read_to_string(path).unwrap()
    }

    #[test]
    fn the_elevated_process_honors_each_choice_and_reports_a_taken_name() {
        for move_mode in [false, true] {
            let root = unique_temp_file_path("AmigaFmTests", "elevated-choice").unwrap();
            let (from, to) = (root.join("Z"), root.join("Do"));
            for name in ["nowy.txt", "obie.txt", "zastąp.txt", "zajęty.txt"] {
                write(from.join(name), "new");
                if name != "nowy.txt" { write(to.join(name), "old"); }
            }
            let item = |name: &str, choice| Item {
                source: from.join(name), destination: to.join(name), choice, expected: LocalPathState::read(&to.join(name)).ok(),
            };
            let items = vec![item("zajęty.txt", Choice::New), item("nowy.txt", Choice::New),
                item("obie.txt", Choice::KeepBoth), item("zastąp.txt", Choice::Replace)];
            let mut done = Vec::new();
            let error = run(items, move_mode, &mut done).unwrap_err().to_string();
            assert!(error.starts_with("zajęty.txt. Nazwa w folderze docelowym jest już zajęta."), "{error}");
            assert_eq!(done, [(from.join("nowy.txt"), to.join("nowy.txt")),
                (from.join("obie.txt"), to.join("obie (2).txt")), (from.join("zastąp.txt"), to.join("zastąp.txt"))]);
            for (name, content) in [("zajęty.txt", "old"), ("obie.txt", "old"), ("obie (2).txt", "new"), ("zastąp.txt", "new")] {
                assert_eq!(text(to.join(name)), content);
            }
            assert!(from.join("zajęty.txt").exists());
            assert_eq!(from.join("obie.txt").exists(), !move_mode);
            fs::remove_dir_all(root).unwrap();
        }
    }

    #[test]
    fn the_elevated_process_never_replaces_a_folder() {
        let root = unique_temp_file_path("AmigaFmTests", "elevated-folder").unwrap();
        write(root.join("Z").join("Folder").join("nowy"), "new");
        write(root.join("Do").join("Folder").join("stary"), "old");
        for choice in [Choice::New, Choice::Replace] {
            let item = Item { source: root.join("Z").join("Folder"), destination: root.join("Do").join("Folder"), choice, expected: None };
            let mut done = Vec::new();
            assert!(run(vec![item], true, &mut done).is_err());
            assert!(done.is_empty());
            assert_eq!(text(root.join("Do").join("Folder").join("stary")), "old");
            assert_eq!(text(root.join("Z").join("Folder").join("nowy")), "new");
        }
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn the_plan_continues_a_joined_folder_and_asks_only_about_open_conflicts() {
        let root = unique_temp_file_path("AmigaFmTests", "elevated-plan").unwrap();
        let (from, to) = (root.join("Z").join("Folder"), root.join("Do").join("Folder"));
        for name in ["gotowy", "nowy", "zajęty", "głębiej\\zajęty"] {
            write(from.join(name), "new");
            if name != "nowy" { write(to.join(name), "old"); }
        }
        write(to.join("tylko tu"), "old");
        let mut state = MergeState::default();
        state.approved.insert(from.clone());
        state.settled.insert(from.join("gotowy"), true);
        let mut asked = Vec::new();
        let mut items = Vec::new();
        let entry = scan(&from, &to, &state, &AtomicBool::new(false)).unwrap();
        let result = plan(&entry, true, true, &mut |source, _, backup| {
            assert!(backup == ConflictBackup::Permanent);
            asked.push(source.to_path_buf());
            if source.starts_with(from.join("głębiej")) { ConflictChoice::Replace } else { ConflictChoice::KeepBoth }
        }, &mut items).unwrap();
        assert_eq!(result, Plan::Complete);
        assert_eq!(asked.len(), 2);
        assert_eq!(items.len(), 5);
        assert_eq!(items.last().unwrap().choice, Choice::RemoveEmptySource);
        fs::remove_file(from.join("gotowy")).unwrap();
        run(items, true, &mut Vec::new()).unwrap();
        assert!(!from.exists());
        for (name, content) in [("tylko tu", "old"), ("zajęty", "old"), ("zajęty (2)", "new"), ("głębiej\\zajęty", "new"), ("nowy", "new")] {
            assert_eq!(text(to.join(name)), content);
        }

        write(from.join("pominięty"), "new");
        write(to.join("pominięty"), "old");
        let mut items = Vec::new();
        let entry = scan(&from, &to, &state, &AtomicBool::new(false)).unwrap();
        let result = plan(&entry, true, true, &mut |_, _, _| ConflictChoice::Skip, &mut items).unwrap();
        assert_eq!(result, Plan::Partial);
        assert!(items.is_empty(), "a folder with a skipped file stays in the source");
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn the_elevated_process_keeps_a_version_saved_after_the_answer() {
        let root = unique_temp_file_path("AmigaFmTests", "elevated-late").unwrap();
        let (from, to) = (root.join("Z").join("plik"), root.join("Do").join("plik"));
        write(from.clone(), "new");
        write(to.clone(), "old");
        let entry = scan(&from, &to, &MergeState::default(), &AtomicBool::new(false)).unwrap();
        let mut items = Vec::new();
        plan(&entry, false, true, &mut |_, _, _| ConflictChoice::Replace, &mut items).unwrap();
        let items: Vec<Item> = serde_json::from_str(&serde_json::to_string(&items).unwrap()).unwrap();
        fs::write(&to, "saved later").unwrap();
        let mut done = Vec::new();
        let error = run(items, true, &mut done).unwrap_err().to_string();
        assert!(error.contains("zmieniła się od czasu potwierdzenia"), "{error}");
        assert!(done.is_empty());
        assert_eq!((text(from), text(to)), ("new".into(), "saved later".into()));
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn a_replaced_file_in_use_is_named_instead_of_its_source() {
        use std::os::windows::fs::OpenOptionsExt;

        let root = unique_temp_file_path("AmigaFmTests", "elevated-busy").unwrap();
        let (from, to) = (root.join("Z").join("plik"), root.join("Do").join("plik"));
        write(from.clone(), "new");
        write(to.clone(), "old");
        let item = Item { source: from, destination: to.clone(), choice: Choice::Replace, expected: LocalPathState::read(&to).ok() };
        let handle = fs::OpenOptions::new().read(true).share_mode(1).open(&to).unwrap();
        let error = run(vec![item], false, &mut Vec::new()).unwrap_err().to_string();
        assert!(error.starts_with(&format!("plik, plik docelowy {}. Plik jest używany.", to.display())), "{error}");
        drop(handle);
        assert_eq!(text(to), "old");
        fs::remove_dir_all(root).unwrap();
    }
}

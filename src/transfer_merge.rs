//! Joins a copied or moved folder with an existing folder of the same name.
//! Every entry is transferred on its own, so entries that exist only in the target stay.
//! Links are ordinary entries here and are never entered.
use super::*;

pub(super) type SharedAnswers = Arc<Mutex<ConflictAnswers>>;

/// Answers given in the conflict window, kept for the pass with administrator rights.
#[derive(Default)]
pub(super) struct ConflictAnswers {
    // Answers "for all": one for ordinary conflicts and one for joining folders.
    policies: [Option<ConflictPolicy>; 2],
    pub(super) last: Option<(PathBuf, ConflictChoice)>,
}

impl ConflictAnswers {
    pub(super) fn for_all(&self, can_keep_both: bool, backup: ConflictBackup) -> Option<ConflictChoice> {
        self.policies[usize::from(backup == ConflictBackup::Merge)]
            .and_then(|policy| policy.for_conflict(can_keep_both, backup))
    }

    pub(super) fn remember_for_all(&mut self, policy: ConflictPolicy) {
        self.policies[usize::from(policy.backup == ConflictBackup::Merge)] = Some(policy);
    }

    pub(super) fn already_given(&self, destination: &Path, backup: ConflictBackup) -> Option<ConflictChoice> {
        let given = self.last.as_ref().filter(|(path, _)| path == destination).map(|(_, choice)| *choice);
        given.filter(|choice| match choice {
            ConflictChoice::KeepBoth => true,
            ConflictChoice::Merge => backup == ConflictBackup::Merge,
            ConflictChoice::Replace => !matches!(backup, ConflictBackup::Merge | ConflictBackup::Folder),
            ConflictChoice::Skip | ConflictChoice::Cancel => false,
        }).or_else(|| self.for_all(true, backup))
    }
}

/// Progress inside joined folders. It survives a retry with sudo or administrator rights.
#[derive(Default)]
pub(super) struct MergeState {
    pub(super) approved: HashSet<PathBuf>,
    /// Entries of joined folders: true when transferred, false when skipped.
    pub(super) settled: HashMap<PathBuf, bool>,
    /// Selected folders joined only in part.
    pub(super) partial: HashSet<PathBuf>,
    pub(super) skipped: ItemCounts,
    pub(super) units: usize,
    pub(super) emptied: Vec<(PathBuf, PathBuf)>,
    pub(super) problems: HashMap<PathBuf, String>,
}

impl MergeState {
    /// Entries of unfinished folders are tried again, so their earlier problems no longer count.
    pub(super) fn restart(&mut self) -> Vec<String> {
        let partial = &self.partial;
        self.problems.retain(|path, _| partial.iter().any(|folder| path.starts_with(folder)));
        self.problems.values().cloned().collect()
    }

    pub(super) fn note(&self, move_mode: bool) -> Option<String> {
        let skipped = self.skipped;
        (skipped.files > 0 || skipped.directories > 0).then(|| format!(
            "W łączonych folderach pominięto: {}{}", counts_description(skipped),
            if move_mode { ". Pominięte pozycje pozostały w źródle" } else { "" },
        ))
    }
}

fn locked(state: &Mutex<MergeState>) -> std::sync::MutexGuard<'_, MergeState> {
    state.lock().unwrap_or_else(std::sync::PoisonError::into_inner)
}

#[derive(Clone, Copy)]
pub(super) enum Place<'a> {
    Local,
    Remote(&'a RemoteLocation, Option<&'a RemoteLocation>),
}

struct Child {
    name: std::ffi::OsString,
    path: PathBuf,
    is_folder: bool,
    counts: ItemCounts,
}

pub(super) fn is_folder(path: &Path) -> io::Result<bool> {
    match fs::symlink_metadata(path) {
        Ok(metadata) => Ok(metadata.is_dir()),
        Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(false),
        Err(error) => Err(error),
    }
}

fn entries(client: &mut RemoteClient, path: &Path) -> io::Result<Vec<RemoteFile>> {
    Ok(client.list_dir(path)?.into_iter().filter(|entry| !matches!(entry.name().as_str(), "." | "..")).collect())
}

impl Place<'_> {
    fn on_server<T>(
        remote: &RemoteLocation,
        fallback: Option<&RemoteLocation>,
        connections: &mut remote_connections::RemoteConnections,
        plain: impl FnOnce(&mut RemoteClient) -> io::Result<T>,
        sudo: impl FnOnce(&RemoteLocation) -> io::Result<T>,
    ) -> io::Result<T> {
        if remote.uses_sftp_sudo() {
            return sudo(remote);
        }
        let mut client = connections.take(&remote.resource)?;
        let result = plain(&mut client);
        connections.give_back(&remote.resource, client, result.is_ok());
        match (result, fallback) {
            (Err(error), Some(fallback)) if is_sftp_retry_error(&error) => sudo(fallback),
            (result, _) => result,
        }
    }

    /// A link to a folder is not a folder.
    fn has_folder(self, path: &Path, connections: &mut remote_connections::RemoteConnections) -> io::Result<bool> {
        let Self::Remote(remote, fallback) = self else { return is_folder(path); };
        Self::on_server(remote, fallback, connections, |client| {
            if !client.exists(path)? {
                return Ok(false);
            }
            let entry = client.stat_for_tree(path)?;
            Ok(entry.is_dir() && !entry.is_symlink())
        }, |remote| match stat_sftp_path_via_sudo(remote, path) {
            Ok((kind, _)) => Ok(kind == SudoItemKind::Directory),
            Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(false),
            Err(error) => Err(error),
        })
    }

    fn children(self, path: &Path, progress: &mut ProgressReporter) -> io::Result<Vec<Child>> {
        let cancel = progress.cancel_flag.clone();
        let Self::Remote(remote, fallback) = self else {
            return fs::read_dir(path)?.map(|entry| {
                let path = entry?.path();
                Ok(Child {
                    name: path.file_name().unwrap_or_default().to_owned(),
                    is_folder: is_folder(&path)?,
                    counts: summarize_path_with_cancel(&path, &cancel)?,
                    path,
                })
            }).collect();
        };
        let child = |name: String, is_folder, counts| Child {
            path: remote_child_path(path, &name), name: name.into(), is_folder, counts,
        };
        Self::on_server(remote, fallback, &mut progress.connections, |client| {
            entries(client, path)?.into_iter().map(|entry| {
                let counts = summarize_remote_entry(client, &entry, &cancel)?;
                Ok(child(entry.name(), entry.is_dir() && !entry.is_symlink(), counts))
            }).collect()
        }, |remote| {
            list_sftp_children_via_sudo(remote, path)?.into_iter().map(|entry| {
                let counts = summarize_sudo_path_with_cancel(remote, &entry.path, &cancel)?;
                Ok(child(entry.name, entry.kind == SudoItemKind::Directory, counts))
            }).collect()
        })
    }

    fn child_path(self, folder: &Path, name: &OsStr, from_server: bool) -> io::Result<PathBuf> {
        match self {
            Self::Local if from_server => transfer_io::local_child(folder, &name.to_string_lossy()),
            Self::Local => Ok(folder.join(name)),
            Self::Remote(..) => Ok(remote_child_path(folder, &name.to_string_lossy())),
        }
    }

    /// Returns false when something appeared in the folder. WebDAV removes whole trees,
    /// so the folder has to be listed first.
    fn remove_empty(self, path: &Path, connections: &mut remote_connections::RemoteConnections) -> io::Result<bool> {
        let Self::Remote(remote, fallback) = self else {
            return match remove_empty_local_dir(path, &fs::symlink_metadata(path)?) {
                Ok(()) => Ok(true),
                Err(error) if error.kind() == io::ErrorKind::DirectoryNotEmpty => Ok(false),
                Err(error) => Err(error),
            };
        };
        Self::on_server(remote, fallback, connections, |client| {
            if !entries(client, path)?.is_empty() {
                return Ok(false);
            }
            client.remove_dir(path).map(|()| true)
        }, |remote| {
            if !list_sftp_children_via_sudo(remote, path)?.is_empty() {
                return Ok(false);
            }
            exec_sftp_sudo_command(&remote.resource, &format!("rmdir -- {}", shell_quote_posix(&remote_shell_path(path))))
                .map(|_| true)
        })
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum Joined {
    Complete,
    /// The user skipped some entries.
    Skipped,
    /// Some entries could not be read or the source folder is not empty.
    Failed,
    Canceled,
}

pub(super) enum Outcome {
    Single(OperationResult),
    Joined(Joined),
}

pub(super) struct Job<'a> {
    pub(super) source: Place<'a>,
    pub(super) destination: Place<'a>,
    pub(super) move_mode: bool,
    pub(super) state: &'a Mutex<MergeState>,
}

type TransferItem<'a> = dyn FnMut(&Path, &Path, ItemCounts, &mut ProgressReporter) -> io::Result<OperationResult> + 'a;

impl Job<'_> {
    pub(super) fn run(
        &self,
        source: &Path,
        destination: &Path,
        counts: ItemCounts,
        progress: &mut ProgressReporter,
        item: &mut TransferItem,
    ) -> io::Result<Outcome> {
        // Local paths were checked before the start.
        if let (Place::Remote(from, _), Place::Remote(to, _)) = (self.source, self.destination)
            && from.resource.stable_key() == to.resource.stable_key() && destination.starts_with(source)
        {
            return Err(io::Error::other("Nie można kopiować ani przenosić pozycji na nią samą lub do jej wnętrza"));
        }
        // Only a folder counts directories. Links are counted as files.
        let approved = locked(self.state).approved.contains(source);
        if counts.directories == 0 || !approved && !self.destination.has_folder(destination, &mut progress.connections)? {
            return item(source, destination, counts, progress).map(Outcome::Single);
        }
        let local = matches!((self.source, self.destination), (Place::Local, Place::Local));
        if !approved {
            let can_keep_both = matches!(self.destination, Place::Local);
            progress.local_transfer_source = local.then(|| source.to_path_buf());
            match progress.ask_merge(destination, can_keep_both, local && self.move_mode)? {
                ConflictChoice::Merge => { locked(self.state).approved.insert(source.to_path_buf()); }
                ConflictChoice::KeepBoth if can_keep_both => {
                    progress.preset_conflict = Some((destination.to_path_buf(), ConflictChoice::KeepBoth));
                    let result = item(source, destination, counts, progress);
                    progress.preset_conflict = None;
                    return result.map(Outcome::Single);
                }
                ConflictChoice::Skip => return Ok(Outcome::Single(OperationResult::Skipped)),
                ConflictChoice::Cancel => return Ok(Outcome::Single(OperationResult::Canceled)),
                ConflictChoice::KeepBoth | ConflictChoice::Replace => return Err(unexpected_conflict_choice()),
            }
        }
        // The emptied source folder is removed, so such a move has no way back.
        progress.undo_unavailable = self.move_mode;
        let result = self.join(source, destination, progress, item);
        progress.undo_unavailable = false;
        result.map(Outcome::Joined)
    }

    fn join(
        &self,
        source: &Path,
        destination: &Path,
        progress: &mut ProgressReporter,
        item: &mut TransferItem,
    ) -> io::Result<Joined> {
        let from_server = matches!(self.source, Place::Remote(..));
        let mut joined = Joined::Complete;
        progress.update("Łączenie folderów.", Some(source), Some(destination));
        for child in self.source.children(source, progress).inspect_err(|_| progress.note_failure(source))? {
            if progress.is_canceled() {
                return Ok(Joined::Canceled);
            }
            let earlier = locked(self.state).settled.get(&child.path).copied();
            if let Some(done) = earlier {
                if !done {
                    progress.publication.skipped.add(child.counts);
                    joined = worse(joined, Joined::Skipped);
                }
                progress.add_counts(child.counts, "Wznawiam pracę na pozostałych pozycjach.", None, None);
                continue;
            }
            progress.failed = None;
            let result = (|| {
                let target = self.destination.child_path(destination, &child.name, from_server)?;
                if child.is_folder && self.destination.has_folder(&target, &mut progress.connections)? {
                    return self.join(&child.path, &target, progress, item);
                }
                Ok(match item(&child.path, &target, child.counts, progress)? {
                    OperationResult::Done => {
                        let mut state = locked(self.state);
                        state.settled.insert(child.path.clone(), true);
                        state.units += 1;
                        Joined::Complete
                    }
                    OperationResult::Skipped => {
                        progress.publication.skipped.add(child.counts);
                        progress.add_counts(child.counts, "Element pominięto.", Some(&child.path), Some(&target));
                        let mut state = locked(self.state);
                        state.settled.insert(child.path.clone(), false);
                        state.skipped.add(child.counts);
                        Joined::Skipped
                    }
                    OperationResult::Canceled => Joined::Canceled,
                })
            })();
            match result {
                Ok(Joined::Canceled) => return Ok(Joined::Canceled),
                Ok(result) => joined = worse(joined, result),
                Err(error) => {
                    progress.note_failure(&child.path);
                    if progress.partial_move_destination.is_some() || !transfer_io::cloud_move::is_busy(&error) {
                        return Err(error);
                    }
                    let problem = failed_items::describe(source, progress.failed.as_deref(), &error);
                    progress.problems.push(problem.clone());
                    locked(self.state).problems.insert(child.path, problem);
                    joined = Joined::Failed;
                }
            }
        }
        if self.move_mode && joined == Joined::Complete {
            if self.source.remove_empty(source, &mut progress.connections).inspect_err(|_| progress.note_failure(source))? {
                locked(self.state).emptied.push((source.to_path_buf(), destination.to_path_buf()));
            } else {
                let problem = format!("{}. W folderze źródłowym pojawiły się nowe pozycje.", display_name(source));
                progress.problems.push(problem.clone());
                locked(self.state).problems.insert(source.to_path_buf(), problem);
                joined = Joined::Failed;
            }
        }
        progress.add_counts(ItemCounts { files: 0, directories: 1, bytes: 0 }, "Połączono foldery.", Some(source), Some(destination));
        Ok(joined)
    }
}

fn worse(first: Joined, second: Joined) -> Joined {
    match (first, second) {
        (Joined::Failed, _) | (_, Joined::Failed) => Joined::Failed,
        (Joined::Skipped, _) | (_, Joined::Skipped) => Joined::Skipped,
        _ => first,
    }
}

pub(super) fn unexpected_conflict_choice() -> io::Error {
    io::Error::other("Ten wybór nie jest dostępny dla tej pozycji")
}

#[cfg(test)]
pub(super) mod tests {
    use super::*;

    pub(crate) fn reporter(choices: &[ConflictChoice]) -> (ProgressReporter, Receiver<ProgressEvent>) {
        let (events, receiver) = mpsc::channel();
        let (answer, answers) = mpsc::channel();
        for choice in choices {
            answer.send(*choice).unwrap();
        }
        let progress = ProgressReporter::new(events, null_mut(), Arc::new(AtomicBool::new(false)),
            "przenoszenie", ItemCounts::default(), answers);
        (progress, receiver)
    }

    struct Folders {
        root: PathBuf,
        from: PathBuf,
        to: PathBuf,
        state: Mutex<MergeState>,
        undo: usize,
    }

    impl Folders {
        fn new(name: &str) -> Self {
            let root = unique_temp_file_path("AmigaFmTests", name).unwrap();
            let (from, to) = (root.join("Z").join("Folder"), root.join("Do").join("Folder"));
            fs::create_dir_all(&from).unwrap();
            fs::create_dir_all(&to).unwrap();
            Self { root, from, to, state: Mutex::default(), undo: 0 }
        }

        fn write(&self, folder: &Path, name: &str, text: &str) {
            let path = folder.join(name);
            fs::create_dir_all(path.parent().unwrap()).unwrap();
            fs::write(path, text).unwrap();
        }

        fn text(&self, name: &str) -> String {
            fs::read_to_string(self.to.join(name)).unwrap()
        }

        fn run(&mut self, move_mode: bool, progress: &mut ProgressReporter) -> io::Result<Outcome> {
            let counts = summarize_path(&self.from).unwrap();
            let undo = &mut self.undo;
            Job { source: Place::Local, destination: Place::Local, move_mode, state: &self.state }
                .run(&self.from, &self.to, counts, progress, &mut |source, destination, counts, progress| {
                    if move_mode {
                        return unsafe { move_item(source, destination, counts, progress, None) };
                    }
                    let (result, step) = unsafe { copy_item(source, destination, destination.parent().unwrap(), counts, progress) }?;
                    *undo += usize::from(step.is_some());
                    Ok(result)
                })
        }
    }

    impl Drop for Folders {
        fn drop(&mut self) {
            let _ = fs::remove_dir_all(&self.root);
        }
    }

    fn joined(result: io::Result<Outcome>) -> Joined {
        match result.unwrap() {
            Outcome::Joined(joined) => joined,
            Outcome::Single(_) => panic!("expected joined folders"),
        }
    }

    #[test]
    fn joining_keeps_target_items_and_moves_the_rest() {
        for move_mode in [false, true] {
            let mut folders = Folders::new("merge");
            for name in ["nowy", "zajęty", "głębiej\\nowy", "głębiej\\zajęty", "cały\\plik"] {
                folders.write(&folders.from, name, "new");
            }
            for name in ["tylko tu", "zajęty", "głębiej\\tylko tu", "głębiej\\zajęty"] {
                folders.write(&folders.to, name, "old");
            }
            let (mut progress, events) = reporter(&[ConflictChoice::Merge, ConflictChoice::KeepBoth, ConflictChoice::KeepBoth]);
            assert_eq!(joined(folders.run(move_mode, &mut progress)), Joined::Complete);
            for name in ["nowy", "zajęty (2)", "głębiej\\nowy", "głębiej\\zajęty (2)", "cały\\plik"] {
                assert_eq!(folders.text(name), "new");
            }
            for name in ["tylko tu", "zajęty", "głębiej\\tylko tu", "głębiej\\zajęty"] {
                assert_eq!(folders.text(name), "old");
            }
            assert_eq!(folders.from.exists(), !move_mode);
            let state = folders.state.lock().unwrap();
            assert_eq!(state.units, 5);
            assert_eq!(state.emptied.len(), if move_mode { 2 } else { 0 });
            if !move_mode { assert_eq!(folders.undo, 5, "every saved entry has its own undo record"); }
            assert_eq!((progress.processed.files, progress.processed.directories), (5, 3));
            let asked: Vec<_> = events.try_iter().filter_map(|event| match event {
                ProgressEvent::Conflict { backup, details, .. } => Some((backup, details)),
                _ => None,
            }).collect();
            assert_eq!(asked.len(), 3, "an inner folder is joined without another question");
            assert!(asked[0].0 == ConflictBackup::Merge);
            assert_eq!(asked[0].1.iter().any(|line| line.contains("Ctrl+Z")), move_mode);
            // A joined move has no undo, so the window must not promise it.
            assert!(asked[1..].iter().all(|(backup, _)| !move_mode || *backup != ConflictBackup::Undoable));
        }
    }

    #[test]
    fn a_skipped_file_keeps_the_moved_folder_in_the_source() {
        let mut folders = Folders::new("merge-skip");
        folders.write(&folders.from, "nowy", "new");
        folders.write(&folders.from, "zajęty", "new");
        folders.write(&folders.to, "zajęty", "old");
        let (mut progress, _events) = reporter(&[ConflictChoice::Merge, ConflictChoice::Skip]);
        assert_eq!(joined(folders.run(true, &mut progress)), Joined::Skipped);
        assert_eq!(folders.text("nowy"), "new");
        assert_eq!(folders.text("zajęty"), "old");
        assert!(folders.from.join("zajęty").exists() && !folders.from.join("nowy").exists());
        assert_eq!(folders.state.lock().unwrap().note(true).unwrap(),
            "W łączonych folderach pominięto: 1 plik. Pominięte pozycje pozostały w źródle");

        // A retry does not ask about the settled file again.
        assert_eq!(joined(folders.run(true, &mut reporter(&[]).0)), Joined::Skipped);
    }

    #[test]
    fn a_folder_and_a_file_of_one_name_never_replace_each_other_silently() {
        let mut folders = Folders::new("merge-clash");
        folders.write(&folders.from, "nazwa", "new file");
        folders.write(&folders.to, "nazwa\\cenny", "old");
        let (mut progress, events) = reporter(&[ConflictChoice::Merge, ConflictChoice::Replace]);
        assert!(folders.run(false, &mut progress).is_err(), "replacing is refused even if it is asked for");
        assert_eq!(folders.text("nazwa\\cenny"), "old");
        assert!(events.try_iter().any(|event| matches!(event, ProgressEvent::Conflict { backup: ConflictBackup::Folder, .. })));
        assert_eq!(joined(folders.run(false, &mut reporter(&[ConflictChoice::KeepBoth]).0)), Joined::Complete);
        assert_eq!(folders.text("nazwa (2)"), "new file");
        assert_eq!(folders.text("nazwa\\cenny"), "old");
    }

    #[test]
    fn links_are_not_entered_on_either_side() {
        for move_mode in [false, true] {
            let mut folders = Folders::new("merge-links");
            let outside = folders.root.join("Poza");
            folders.write(&outside, "cenny", "outside");
            let link = |path: PathBuf| {
                let made = Command::new("cmd").args(["/d", "/c", "mklink", "/J"]).arg(path).arg(&outside).output().unwrap();
                assert!(made.status.success());
            };
            folders.write(&folders.from, "podfolder\\cenny", "new");
            link(folders.to.join("podfolder"));
            let (mut progress, _events) = reporter(&[ConflictChoice::Merge, ConflictChoice::KeepBoth]);
            assert_eq!(joined(folders.run(move_mode, &mut progress)), Joined::Complete);
            assert_eq!(fs::read_to_string(outside.join("cenny")).unwrap(), "outside");
            assert_eq!(folders.text("podfolder (2)\\cenny"), "new");

            // A link to the target folder itself is not joined either.
            fs::create_dir_all(&folders.from).unwrap();
            let moved = folders.root.join("Przeniesiony");
            fs::rename(&folders.to, &moved).unwrap();
            link(folders.to.clone());
            folders.state = Mutex::default();
            let result = folders.run(move_mode, &mut reporter(&[ConflictChoice::Skip]).0).unwrap();
            assert!(matches!(result, Outcome::Single(OperationResult::Skipped)));
            fs::remove_dir(&folders.to).unwrap();
        }
    }

    #[test]
    fn keeping_both_folders_asks_once_and_a_busy_file_does_not_stop_the_others() {
        use std::os::windows::fs::OpenOptionsExt;

        let mut folders = Folders::new("merge-busy");
        for name in ["a", "b zajęty", "c"] {
            folders.write(&folders.from, name, "new");
        }
        folders.write(&folders.to, "tylko tu", "old");
        assert!(matches!(folders.run(false, &mut reporter(&[ConflictChoice::KeepBoth]).0).unwrap(),
            Outcome::Single(OperationResult::Done)));
        assert!(folders.to.with_file_name("Folder (2)").join("c").exists());
        assert_eq!(fs::read_dir(&folders.to).unwrap().count(), 1);

        let handle = fs::OpenOptions::new().read(true).share_mode(0).open(folders.from.join("b zajęty")).unwrap();
        let (mut progress, _events) = reporter(&[ConflictChoice::Merge]);
        assert_eq!(joined(folders.run(true, &mut progress)), Joined::Failed);
        drop(handle);
        assert_eq!(progress.problems.len(), 1);
        assert!(progress.problems[0].starts_with("Folder, plik b zajęty. "), "{}", progress.problems[0]);
        assert!(folders.to.join("a").exists() && folders.to.join("c").exists());
        assert_eq!(fs::read_to_string(folders.from.join("b zajęty")).unwrap(), "new");
    }

    #[test]
    fn earlier_answers_apply_only_to_the_same_kind_of_conflict() {
        let path = Path::new(r"C:\Cel\plik");
        let mut answers = ConflictAnswers { last: Some((path.into(), ConflictChoice::Replace)), ..Default::default() };
        assert!(answers.already_given(path, ConflictBackup::Permanent) == Some(ConflictChoice::Replace));
        assert!(answers.already_given(path, ConflictBackup::Folder).is_none());
        assert!(answers.already_given(Path::new(r"C:\Cel\inny"), ConflictBackup::Permanent).is_none());
        // Agreeing to a version kept in the Recycle Bin is not consent to a permanent loss.
        answers.last = None;
        answers.remember_for_all(ConflictPolicy { choice: ConflictChoice::Replace, backup: ConflictBackup::Undoable });
        assert!(answers.already_given(path, ConflictBackup::Permanent).is_none());
        answers.remember_for_all(ConflictPolicy { choice: ConflictChoice::Skip, backup: ConflictBackup::Undoable });
        assert!(answers.already_given(path, ConflictBackup::Permanent) == Some(ConflictChoice::Skip));
    }
}

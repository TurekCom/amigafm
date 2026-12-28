//! Joins a copied or moved folder with an existing folder of the same name.
//! Every entry is transferred on its own, so entries that exist only in the target stay.
//! Links are ordinary entries here and are never entered.
use super::*;
use transfer_io::LocalPathState;

pub(super) type SharedAnswers = Arc<Mutex<ConflictAnswers>>;

/// Answers given in the conflict window, kept for the pass with administrator rights.
#[derive(Default)]
pub(super) struct ConflictAnswers {
    // Answers "for all": one for ordinary conflicts and one for joining folders.
    policies: [Option<ConflictPolicy>; 2],
    /// The question is about an item saved by this operation. "Replace all" given for
    /// earlier items does not cover it, until it is chosen for such an item.
    pub(super) saved_here: bool,
    replace_saved_here: bool,
    pub(super) last: Option<Answer>,
}

pub(super) struct Answer {
    pub(super) destination: PathBuf,
    /// The item that was described to the user.
    pub(super) version: Option<LocalPathState>,
    pub(super) policy: ConflictPolicy,
}

impl ConflictAnswers {
    pub(super) fn for_all(&self, can_keep_both: bool, backup: ConflictBackup) -> Option<ConflictChoice> {
        self.policies[usize::from(backup == ConflictBackup::Merge)]
            .filter(|policy| policy.choice != ConflictChoice::Replace || !self.saved_here || self.replace_saved_here)
            .and_then(|policy| policy.for_conflict(can_keep_both, backup))
    }

    pub(super) fn remember_for_all(&mut self, policy: ConflictPolicy) {
        self.replace_saved_here |= self.saved_here && policy.choice == ConflictChoice::Replace;
        self.policies[usize::from(policy.backup == ConflictBackup::Merge)] = Some(policy);
    }

    pub(super) fn already_given(&self, destination: &Path, backup: ConflictBackup) -> Option<ConflictChoice> {
        // A version kept in the Recycle Bin or changed since then needs a new answer.
        self.last.as_ref()
            .filter(|answer| answer.destination == destination && answer.policy.choice != ConflictChoice::Skip
                && answer.version == LocalPathState::read(destination).ok())
            .and_then(|answer| answer.policy.for_conflict(true, backup))
            .or_else(|| self.for_all(true, backup))
    }
}

/// Progress inside joined folders. It survives a retry with sudo or administrator rights.
#[derive(Clone, Default)]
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
    /// Saved items by their target name without the case of letters.
    saved: HashMap<String, Saved>,
}

#[derive(Clone)]
struct Saved {
    source: PathBuf,
    destination: PathBuf,
    /// The name was taken, so the item got a number.
    renamed: bool,
}

impl MergeState {
    /// Entries of unfinished folders are tried again, so their earlier problems no longer count.
    pub(super) fn restart(&mut self) -> Vec<String> {
        let partial = &self.partial;
        self.problems.retain(|path, _| partial.iter().any(|folder| path.starts_with(folder)));
        self.problems.values().cloned().collect()
    }

    /// Tells what was left out and what was already done in the folders that were not finished.
    pub(super) fn note(&self, move_mode: bool, committed: &HashSet<PathBuf>) -> Option<String> {
        let unfinished: Vec<_> = self.approved.iter().filter(|folder| !committed.contains(*folder)).collect();
        let done = self.settled.iter()
            .filter(|(path, done)| **done && unfinished.iter().any(|folder| path.starts_with(folder))).count();
        let mut parts = Vec::new();
        if done > 0 {
            parts.push(format!("W łączonych folderach {}: {}", if move_mode { "przeniesiono" } else { "skopiowano" },
                pluralized_elements(done)));
        }
        let skipped = self.skipped;
        if skipped.files > 0 || skipped.directories > 0 {
            parts.push(format!("W łączonych folderach pominięto: {}{}", counts_description(skipped),
                if move_mode { ". Pominięte pozycje pozostały w źródle" } else { "" }));
        }
        if done > 0 && unfinished.iter().any(|folder| !self.partial.contains(*folder)) {
            parts.push(if move_mode { "Reszta pozostała w źródle" } else { "Reszty nie skopiowano" }.to_owned());
        }
        (!parts.is_empty()).then(|| parts.join(". "))
    }

    fn saved_name(destination: &Path) -> String {
        destination.to_string_lossy().to_lowercase()
    }

    /// Names that differ only in case are one name on most disks. True when another source
    /// of this operation has already taken it.
    fn is_saved_by_another(&self, source: &Path, destination: &Path) -> bool {
        self.saved.get(&Self::saved_name(destination))
            .is_some_and(|saved| saved.source != source && saved.destination != destination)
    }

    /// The other source that this operation has saved under exactly this name.
    fn saved_from(&self, source: &Path, destination: &Path) -> Option<PathBuf> {
        self.saved.get(&Self::saved_name(destination))
            .filter(|saved| saved.source != source && saved.destination == destination && !saved.renamed)
            .map(|saved| saved.source.clone())
    }

    fn remember_saved(&mut self, source: &Path, destination: &Path, renamed: bool) {
        self.saved.entry(Self::saved_name(destination)).or_insert_with(|| Saved {
            source: source.to_path_buf(), destination: destination.to_path_buf(), renamed,
        });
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
    /// None for a folder, which may be joined entry by entry and never counted as a whole.
    counts: Option<ItemCounts>,
}

/// Moves of files with an unchanged name follow from the move of their folder.
pub(super) fn keep_outermost_moves(moves: &mut Vec<(PathBuf, PathBuf)>) {
    let targets: HashMap<_, _> = moves.iter().cloned().collect();
    moves.retain(|(from, to)| {
        let implied = || Some(targets.get(from.parent()?)?.join(from.file_name()?));
        implied().is_none_or(|implied| implied != *to)
    });
}

/// The same folder can be reached under two addresses, for example through a share.
pub(super) fn check_different_folders(source: &Path, destination: &Path) -> io::Result<()> {
    let identity = |path: &Path| LocalPathState::read(path).ok().and_then(|state| state.file_identity());
    if identity(source).is_some_and(|source| identity(destination) == Some(source)) {
        return Err(io::Error::other("Folder źródłowy i docelowy to ten sam folder pod innym adresem"));
    }
    Ok(())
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
            // An FTP folder left out of the listing could be a link, so it is not joined.
            let entry = if matches!(client, RemoteClient::Ftp(_)) {
                match client.stat(path) {
                    Err(error) if is_not_found_error(&error) => return Ok(false),
                    entry => entry?,
                }
            } else if client.exists(path)? {
                client.stat_for_tree(path)?
            } else {
                return Ok(false);
            };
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
                let is_folder = is_folder(&path)?;
                Ok(Child {
                    name: path.file_name().unwrap_or_default().to_owned(),
                    is_folder,
                    counts: if is_folder { None } else { Some(summarize_path_with_cancel(&path, &cancel)?) },
                    path,
                })
            }).collect();
        };
        let mut listing = None;
        let child = |name: String, is_folder, counts| Child {
            path: remote_child_path(path, &name), name: name.into(), is_folder, counts,
        };
        let children = Self::on_server(remote, fallback, &mut progress.connections, |client| {
            let entries = entries(client, path)?;
            listing = Some(remote_connections::Listing::new(path, &entries));
            entries.into_iter().map(|entry| {
                let is_folder = entry.is_dir() && !entry.is_symlink();
                let counts = if is_folder { None } else { Some(summarize_remote_entry(client, &entry, &cancel)?) };
                Ok(child(entry.name(), is_folder, counts))
            }).collect()
        }, |remote| {
            Ok(list_sftp_children_via_sudo(remote, path)?.into_iter().map(|entry| {
                let is_folder = entry.kind == SudoItemKind::Directory;
                let counts = (!is_folder).then_some(ItemCounts { files: 1, directories: 0, bytes: entry.size });
                child(entry.name, is_folder, counts)
            }).collect())
        })?;
        progress.connections.listings.source = listing;
        Ok(children)
    }

    /// Whether the folder has exactly this name. Case matters, so README does not answer for readme.
    fn has_exact_name(self, path: &Path, connections: &mut remote_connections::RemoteConnections) -> io::Result<bool> {
        if let Some(entry) = connections.listings.target_entry(path) {
            return Ok(entry.is_some());
        }
        // Sudo means a system with case-sensitive names.
        let Self::Remote(remote, fallback) = self else { return Ok(false); };
        let entries = Self::on_server(remote, fallback, connections, |client| {
            remote_parent_path(path).map(|parent| entries(client, &parent)).transpose()
        }, |_| Ok(None))?;
        Ok(entries.is_none_or(|entries| entries.iter().any(|entry| entry.path().file_name() == path.file_name())))
    }

    fn count(self, child: &Child, progress: &mut ProgressReporter) -> io::Result<ItemCounts> {
        if let Some(counts) = child.counts {
            return Ok(counts);
        }
        let cancel = progress.cancel_flag.clone();
        let Self::Remote(remote, fallback) = self else { return summarize_path_with_cancel(&child.path, &cancel); };
        let listed = progress.connections.listings.source_entry(&child.path).cloned();
        Self::on_server(remote, fallback, &mut progress.connections, |client| {
            let entry = match listed {
                Some(entry) => entry,
                None => client.stat_for_tree(&child.path)?,
            };
            summarize_remote_entry(client, &entry, &cancel)
        }, |remote| summarize_sudo_path_with_cancel(remote, &child.path, &cancel))
    }

    /// Lists the folders in a server target once. None for a local target, which is quick to ask.
    fn folders(self, path: &Path, progress: &mut ProgressReporter) -> io::Result<Option<HashSet<std::ffi::OsString>>> {
        let Self::Remote(remote, fallback) = self else { return Ok(None); };
        let mut listing = None;
        let folders = Self::on_server(remote, fallback, &mut progress.connections, |client| {
            let saved = listing.insert(remote_connections::Listing::new(path, &entries(client, path)?));
            Ok(saved.entries().filter(|entry| entry.is_dir() && !entry.is_symlink()).map(|entry| entry.name().into()).collect())
        }, |remote| {
            Ok(list_sftp_children_via_sudo(remote, path)?.into_iter()
                .filter(|entry| entry.kind == SudoItemKind::Directory).map(|entry| entry.name.into()).collect())
        })?;
        progress.connections.listings.target = listing;
        Ok(Some(folders))
    }

    fn child_path(self, folder: &Path, name: &OsStr, from_server: bool) -> io::Result<PathBuf> {
        match self {
            Self::Local if from_server => transfer_io::local_child(folder, &name.to_string_lossy()),
            Self::Local => Ok(folder.join(name)),
            Self::Remote(..) => Ok(remote_child_path(folder, &name.to_string_lossy())),
        }
    }

    /// Returns false when the folder still holds something. An FTP server can refuse it
    /// because of files that it does not list.
    fn remove_empty(self, path: &Path, connections: &mut remote_connections::RemoteConnections) -> io::Result<bool> {
        let Self::Remote(remote, fallback) = self else {
            // On FAT disks a folder watched by a panel would stay until the watcher ends.
            let _released = panel_watch::release_below(path);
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
            match client {
                RemoteClient::WebDav(..) => transfer_io::remove_empty_webdav_folder(client, path),
                RemoteClient::Ftp(_) => match client.remove_dir(path) {
                    Err(error) if client.stat(path).is_ok() && !is_sftp_retry_error(&error) => Ok(false),
                    result => result.map(|()| true),
                },
                _ => client.remove_dir(path).map(|()| true),
            }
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
        let result = self.start(source, destination, counts, progress, item);
        // Counting and copying report a cancellation as an error.
        if result.is_err() && progress.is_canceled() && progress.partial_move_destination.is_none()
            && result.as_ref().is_err_and(is_canceled_io_error)
        {
            return Ok(Outcome::Joined(Joined::Canceled));
        }
        result
    }

    fn start(
        &self,
        source: &Path,
        destination: &Path,
        counts: ItemCounts,
        progress: &mut ProgressReporter,
        item: &mut TransferItem,
    ) -> io::Result<Outcome> {
        // Only a folder counts directories. Links are counted as files.
        let approved = locked(self.state).approved.contains(source);
        let repeated = !approved && self.is_repeated(source, destination, progress)?;
        if counts.directories == 0 || repeated
            || !approved && !self.destination.has_folder(destination, &mut progress.connections)?
        {
            return self.single(source, destination, counts, progress, item).map(Outcome::Single);
        }
        let local = matches!((self.source, self.destination), (Place::Local, Place::Local));
        if local {
            check_different_folders(source, destination)?;
        }
        if !approved {
            let can_keep_both = matches!(self.destination, Place::Local);
            progress.local_transfer_source = local.then(|| source.to_path_buf());
            progress.saved_from = locked(self.state).saved_from(source, destination);
            let choice = progress.ask_merge(destination, can_keep_both, local && self.move_mode);
            progress.saved_from = None;
            match choice? {
                ConflictChoice::Merge => { locked(self.state).approved.insert(source.to_path_buf()); }
                ConflictChoice::KeepBoth if can_keep_both => {
                    progress.preset_conflict = Some((destination.to_path_buf(), ConflictChoice::KeepBoth));
                    let result = self.single(source, destination, counts, progress, item);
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

    /// True when another source of this operation has just been saved under the same name,
    /// for example README and readme. Neither copy may replace the other.
    fn is_repeated(&self, source: &Path, destination: &Path, progress: &mut ProgressReporter) -> io::Result<bool> {
        let saved = locked(self.state).is_saved_by_another(source, destination);
        Ok(saved && !self.destination.has_exact_name(destination, &mut progress.connections)?)
    }

    fn single(
        &self,
        source: &Path,
        destination: &Path,
        counts: ItemCounts,
        progress: &mut ProgressReporter,
        item: &mut TransferItem,
    ) -> io::Result<OperationResult> {
        if self.is_repeated(source, destination, progress)? {
            let choice = if matches!(self.destination, Place::Local) { ConflictChoice::KeepBoth } else { ConflictChoice::Skip };
            progress.preset_conflict = Some((destination.to_path_buf(), choice));
        }
        progress.saved_from = locked(self.state).saved_from(source, destination);
        let numbered = progress.numbered_copies.len();
        let result = item(source, destination, counts, progress);
        progress.preset_conflict = None;
        progress.saved_from = None;
        if matches!(result, Ok(OperationResult::Done)) {
            locked(self.state).remember_saved(source, destination, progress.numbered_copies.len() > numbered);
            progress.connections.listings.forget_target(destination);
        }
        result
    }

    fn join(
        &self,
        source: &Path,
        destination: &Path,
        progress: &mut ProgressReporter,
        item: &mut TransferItem,
    ) -> io::Result<Joined> {
        let outer = std::mem::take(&mut progress.connections.listings);
        let result = self.join_entries(source, destination, progress, item);
        progress.connections.listings = outer;
        if result.is_ok() {
            locked(self.state).remember_saved(source, destination, false);
        }
        result
    }

    fn join_entries(
        &self,
        source: &Path,
        destination: &Path,
        progress: &mut ProgressReporter,
        item: &mut TransferItem,
    ) -> io::Result<Joined> {
        let from_server = matches!(self.source, Place::Remote(..));
        let mut joined = Joined::Complete;
        progress.update("Łączenie folderów.", Some(source), Some(destination));
        let children = self.source.children(source, progress).inspect_err(|_| progress.note_failure(source))?;
        let folders = self.destination.folders(destination, progress).inspect_err(|_| progress.note_failure(destination))?;
        for child in children {
            if progress.is_canceled() {
                return Ok(Joined::Canceled);
            }
            let earlier = locked(self.state).settled.get(&child.path).copied();
            if let Some(done) = earlier {
                let counts = self.source.count(&child, progress).unwrap_or_default();
                if !done {
                    progress.publication.skipped.add(counts);
                    joined = worse(joined, Joined::Skipped);
                }
                progress.add_counts(counts, "Wznawiam pracę na pozostałych pozycjach.", None, None);
                continue;
            }
            progress.failed = None;
            let result = (|| {
                let target = self.destination.child_path(destination, &child.name, from_server)?;
                let exists = |folders: &Option<HashSet<_>>| match folders {
                    Some(folders) => Ok(folders.contains(&child.name)),
                    None => is_folder(&target),
                };
                if child.is_folder && exists(&folders)? && !self.is_repeated(&child.path, &target, progress)? {
                    return self.join(&child.path, &target, progress, item);
                }
                let counts = self.source.count(&child, progress)?;
                Ok(match self.single(&child.path, &target, counts, progress, item)? {
                    OperationResult::Done => {
                        let mut state = locked(self.state);
                        state.settled.insert(child.path.clone(), true);
                        state.units += 1;
                        Joined::Complete
                    }
                    OperationResult::Skipped => {
                        progress.publication.skipped.add(counts);
                        progress.add_counts(counts, "Element pominięto.", Some(&child.path), Some(&target));
                        let mut state = locked(self.state);
                        state.settled.insert(child.path.clone(), false);
                        state.skipped.add(counts);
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
                let problem = format!("{}. Folder źródłowy pozostał, bo zawiera nowe albo ukryte pozycje.", display_name(source));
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
                        return unsafe { move_item(source, destination, counts, progress, Some(&mut None)) };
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
        folders.state.lock().unwrap().partial.insert(folders.from.clone());
        assert_eq!(folders.state.lock().unwrap().note(true, &HashSet::new()).unwrap(),
            "W łączonych folderach przeniesiono: 1 element. W łączonych folderach pominięto: 1 plik. Pominięte pozycje pozostały w źródle");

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
    fn a_canceled_join_tells_what_was_already_moved() {
        let mut folders = Folders::new("merge-cancel");
        for name in ["a", "b", "c"] {
            folders.write(&folders.from, name, "new");
        }
        folders.write(&folders.to, "b", "old");
        let (mut progress, _events) = reporter(&[ConflictChoice::Merge, ConflictChoice::Cancel]);
        assert_eq!(joined(folders.run(true, &mut progress)), Joined::Canceled);
        assert_eq!(folders.text("b"), "old");
        assert!(folders.from.join("b").exists() && folders.from.join("c").exists());
        let state = folders.state.lock().unwrap();
        assert_eq!(state.note(true, &HashSet::new()).unwrap(),
            "W łączonych folderach przeniesiono: 1 element. Reszta pozostała w źródle");
        assert_eq!(state.note(true, &HashSet::from([folders.from.clone()])), None);
        drop(state);

        // An interrupted count or copy is a cancellation too.
        let mut progress = reporter(&[]).0;
        progress.cancel_flag.store(true, Ordering::Relaxed);
        assert_eq!(joined(folders.run(true, &mut progress)), Joined::Canceled);
        assert!(folders.from.join("c").exists());
    }

    #[test]
    fn two_sources_with_one_name_on_the_disk_are_both_kept() {
        let folders = Folders::new("merge-case");
        let state = Mutex::default();
        let job = Job { source: Place::Local, destination: Place::Local, move_mode: true, state: &state };
        let (mut progress, _events) = reporter(&[ConflictChoice::Replace]);
        folders.write(&folders.to, "readme", "old");
        for (folder, name) in [("1", "README"), ("2", "readme")] {
            let source = folders.from.join(folder).join(name);
            folders.write(source.parent().unwrap(), name, folder);
            let counts = summarize_path(&source).unwrap();
            // The second answer comes from the program. A question would find the channel closed.
            let result = job.run(&source, &folders.to.join(name), counts, &mut progress,
                &mut |source, destination, counts, progress| unsafe { move_item(source, destination, counts, progress, None) });
            assert!(matches!(result.unwrap(), Outcome::Single(OperationResult::Done)));
        }
        assert_eq!((folders.text("README"), folders.text("readme (2)")), ("1".into(), "2".into()));
    }

    #[test]
    fn the_same_name_from_another_folder_is_asked_about() {
        for answer in [ConflictChoice::Skip, ConflictChoice::KeepBoth] {
            let folders = Folders::new("merge-same-name");
            let state = Mutex::default();
            let job = Job { source: Place::Local, destination: Place::Local, move_mode: false, state: &state };
            let (mut progress, events) = reporter(&[answer]);
            let mut results = Vec::new();
            for folder in ["1", "2"] {
                let source = folders.from.join(folder).join("Rok.txt");
                folders.write(source.parent().unwrap(), "Rok.txt", folder);
                let counts = summarize_path(&source).unwrap();
                let result = job.run(&source, &folders.to.join("Rok.txt"), counts, &mut progress,
                    &mut |source, destination, counts, progress| unsafe { move_item(source, destination, counts, progress, None) });
                results.push(matches!(result.unwrap(), Outcome::Single(OperationResult::Done)));
            }
            assert_eq!(results, [true, answer != ConflictChoice::Skip]);
            assert_eq!(folders.text("Rok.txt"), "1");
            assert_eq!(folders.to.join("Rok (2).txt").exists(), answer == ConflictChoice::KeepBoth);
            let asked: Vec<_> = events.try_iter().filter_map(|event| match event {
                ProgressEvent::Conflict { details, .. } => Some(details.join(" ")),
                _ => None,
            }).collect();
            assert_eq!(asked.len(), 1);
            assert!(asked[0].contains(&folders.from.join("1").join("Rok.txt").display().to_string()), "{asked:?}");
        }
    }

    #[test]
    fn a_folder_of_the_same_name_from_another_folder_can_be_joined() {
        let folders = Folders::new("merge-same-folder");
        let state = Mutex::default();
        let job = Job { source: Place::Local, destination: Place::Local, move_mode: false, state: &state };
        let (mut progress, events) = reporter(&[ConflictChoice::Merge, ConflictChoice::Skip]);
        for folder in ["1", "2"] {
            let source = folders.from.join(folder).join("Rok");
            folders.write(&source, "wspólny", folder);
            folders.write(&source, folder, folder);
            let counts = summarize_path(&source).unwrap();
            job.run(&source, &folders.to.join("Rok"), counts, &mut progress,
                &mut |source, destination, counts, progress| unsafe {
                    copy_item(source, destination, destination.parent().unwrap(), counts, progress).map(|(result, _)| result)
                }).unwrap();
        }
        assert_eq!(events.try_iter().filter(|event| matches!(event, ProgressEvent::Conflict { .. })).count(), 2);
        assert_eq!(["Rok\\1", "Rok\\2", "Rok\\wspólny"].map(|name| folders.text(name)), ["1", "2", "1"]);
        assert!(!folders.to.join("Rok (2)").exists());
    }

    #[test]
    fn replacing_all_does_not_cover_items_saved_by_the_same_operation() {
        let policy = |choice| ConflictPolicy { choice, backup: ConflictBackup::Permanent };
        let mut answers = ConflictAnswers::default();
        answers.remember_for_all(policy(ConflictChoice::Replace));
        assert!(answers.for_all(true, ConflictBackup::Permanent) == Some(ConflictChoice::Replace));
        answers.saved_here = true;
        assert!(answers.for_all(true, ConflictBackup::Permanent).is_none());
        for choice in [ConflictChoice::Skip, ConflictChoice::KeepBoth] {
            answers.remember_for_all(policy(choice));
            assert!(answers.for_all(true, ConflictBackup::Permanent) == Some(choice));
        }
        answers.remember_for_all(policy(ConflictChoice::Replace));
        assert!(answers.for_all(true, ConflictBackup::Permanent) == Some(ConflictChoice::Replace), "chosen for such an item");
    }

    #[test]
    fn removing_an_emptied_folder_releases_its_watchers() {
        let folders = Folders::new("merge-watched");
        let inside = folders.from.join("sub");
        fs::create_dir(&inside).unwrap();
        let token = Arc::new(panel_watch::LoadToken::new(PanelSort::default()));
        let stop = token.clone();
        let (events, updates) = mpsc::channel();
        let task = thread::spawn(move || {
            let watch = panel_watch::Watch::open(&inside).expect("local folder");
            events.send(()).unwrap();
            watch.run(&stop, null_mut(), false, false, |_, _| events.send(()).is_ok());
        });
        updates.recv_timeout(Duration::from_secs(20)).unwrap();
        // The folder is not empty and stays. A watcher that let go reads its folder again.
        assert!(!Place::Local.remove_empty(&folders.from, &mut Default::default()).unwrap());
        updates.recv_timeout(Duration::from_secs(20)).unwrap();
        assert!(Place::Local.remove_empty(&folders.from.join("sub"), &mut Default::default()).unwrap());
        assert!(Place::Local.remove_empty(&folders.from, &mut Default::default()).unwrap());
        token.cancel();
        task.join().unwrap();
    }

    #[test]
    #[ignore = "requires an accessible Windows Recycle Bin on the test volume"]
    fn only_a_transfer_without_joining_promises_undo() {
        let folders = Folders::new("merge-undo");
        folders.write(&folders.from, "plik", "new");
        folders.write(&folders.to, "plik", "old");
        for (undo_unavailable, expected) in [(false, ConflictBackup::Undoable), (true, ConflictBackup::Recycled)] {
            let (mut progress, events) = reporter(&[ConflictChoice::Skip]);
            progress.undo_unavailable = undo_unavailable;
            let source = folders.from.join("plik");
            let counts = summarize_path(&source).unwrap();
            unsafe { copy_item(&source, &folders.to.join("plik"), &folders.to, counts, &mut progress) }.unwrap();
            assert!(events.try_iter().any(|event| matches!(event, ProgressEvent::Conflict { backup, .. } if backup == expected)));
        }
    }

    #[test]
    fn a_folder_is_not_joined_with_itself() {
        let folders = Folders::new("merge-same");
        folders.write(&folders.from, "plik", "new");
        assert!(check_different_folders(&folders.from, &folders.from.join("..").join("folder")).is_err());
        check_different_folders(&folders.from, &folders.to).unwrap();
    }

    #[test]
    fn only_moves_that_change_a_name_are_listed_next_to_the_move_of_their_folder() {
        let path = |name: &str| PathBuf::from(name);
        let mut moves = vec![
            (path(r"C:\Z\F\a"), path(r"D:\F\a")), (path(r"C:\Z\F\b"), path(r"D:\F\b (2)")),
            (path(r"C:\Z\F\sub\c"), path(r"D:\F\sub\c")), (path(r"C:\Z\F\sub"), path(r"D:\F\sub")),
            (path(r"C:\Z\F"), path(r"D:\F")), (path(r"C:\Z\G\x"), path(r"D:\G\x")),
        ];
        keep_outermost_moves(&mut moves);
        assert_eq!(moves, [(path(r"C:\Z\F\b"), path(r"D:\F\b (2)")), (path(r"C:\Z\F"), path(r"D:\F")),
            (path(r"C:\Z\G\x"), path(r"D:\G\x"))]);
    }

    #[test]
    fn links_are_not_entered_on_either_side() {
        for move_mode in [false, true] {
            let mut folders = Folders::new("merge-links");
            let outside = folders.root.join("Poza");
            folders.write(&outside, "cenny", "outside");
            let link = |path: PathBuf| {
                let made = Command::new("cmd").args(["/d", "/c", "mklink", "/J"]).arg(path).arg(&outside)
                    .creation_flags(CREATE_NO_WINDOW_FLAG).output().unwrap();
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
        let answer = |backup| Some(Answer {
            destination: path.into(), version: None, policy: ConflictPolicy { choice: ConflictChoice::Replace, backup },
        });
        let mut answers = ConflictAnswers { last: answer(ConflictBackup::Undoable), ..Default::default() };
        assert!(answers.already_given(path, ConflictBackup::Permanent).is_none(), "the Recycle Bin was promised");
        answers.last = answer(ConflictBackup::Permanent);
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

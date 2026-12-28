use std::path::{Component, Prefix};

use super::transfer_io::{self, CopySnapshot, LocalCopyMode, LocalPathState, LocalPublication, MoveSourceSnapshot};
use super::*;

const HISTORY_LIMIT: usize = 50;

#[derive(Clone, Copy)]
pub(super) enum Kind {
    Rename,
    Move,
    ArchiveMove,
    ArchiveFolder,
    ArchiveDelete,
    CopyIntoArchive,
    MoveIntoArchive,
    Copy,
    Recycle,
    CreateFile,
    CreateFolder,
}

impl Kind {
    fn caption(self) -> &'static str {
        match self {
            Self::Rename => "Cofanie zmiany nazwy",
            Self::Move => "Cofanie przeniesienia",
            Self::ArchiveMove => "Cofanie przeniesienia z archiwum",
            Self::ArchiveFolder => "Cofanie utworzenia folderu w archiwum",
            Self::ArchiveDelete => "Przywracanie wpisów w archiwum",
            Self::CopyIntoArchive => "Cofanie kopiowania do archiwum",
            Self::MoveIntoArchive => "Cofanie przeniesienia do archiwum",
            Self::Copy => "Cofanie kopiowania",
            Self::Recycle => "Przywracanie z Kosza Windows",
            Self::CreateFile => "Cofanie utworzenia pliku",
            Self::CreateFolder => "Cofanie utworzenia folderu",
        }
    }

    fn success(self, replacement: bool) -> &'static str {
        if replacement {
            return match self {
                Self::Move => "Cofnięto przeniesienie. Przywrócono zastąpione pozycje",
                Self::ArchiveMove => "Przywrócono wpisy w archiwum i zastąpione pozycje",
                _ => "Cofnięto kopiowanie. Przywrócono zastąpione pozycje",
            };
        }
        match self {
            Self::Rename => "Cofnięto zmianę nazwy",
            Self::Move => "Cofnięto przeniesienie",
            Self::ArchiveMove => "Cofnięto przeniesienie z archiwum",
            Self::ArchiveFolder => "Cofnięto utworzenie folderu w archiwum",
            Self::ArchiveDelete => "Przywrócono wpisy w archiwum",
            Self::CopyIntoArchive => "Cofnięto kopiowanie do archiwum",
            Self::MoveIntoArchive => "Cofnięto przeniesienie do archiwum",
            Self::Copy => "Cofnięto kopiowanie. Kopie przeniesiono do Kosza",
            Self::Recycle => "Przywrócono z Kosza Windows",
            Self::CreateFile => "Cofnięto utworzenie pliku",
            Self::CreateFolder => "Cofnięto utworzenie folderu",
        }
    }
}

#[derive(Default)]
pub(super) struct History {
    groups: Vec<Group>,
    unavailable: Option<&'static str>,
}

#[derive(Default)]
struct ReferenceCollisions {
    deferred: Vec<deferred_files::DeferredMoveCollision>,
    favorites: Vec<favorites::FavoriteMoveCollision>,
}

#[derive(Default)]
pub(super) struct Changes(Vec<PathChange>);

pub(super) enum PathChange {
    Moved { from: PathBuf, to: PathBuf },
    Removed(PathBuf),
    Updated(PathBuf),
}

/// Finds the moves of many paths at once. One comparison with every move
/// for each row of long lists would stop the window for seconds.
pub(super) struct Moves<'a> {
    changes: &'a [PathChange],
    places: HashMap<&'a Path, Vec<usize>>,
}

impl Moves<'_> {
    /// The same result as `Changes::follow_moves`, also for a path moved more than once.
    pub(super) fn follow(&self, path: &mut PathBuf) -> bool {
        let mut next = 0;
        let mut changed = false;
        while let Some(index) = path.ancestors()
            .filter_map(|folder| self.places.get(folder)?.iter().copied().find(|&index| index >= next)).min()
        {
            if let PathChange::Moved { from, to } = &self.changes[index] {
                changed |= redirect_path(path, from, to);
            }
            next = index + 1;
        }
        changed
    }
}

impl Changes {
    pub(super) fn moves(&self) -> Moves<'_> {
        let mut places: HashMap<&Path, Vec<usize>> = HashMap::new();
        for (index, change) in self.0.iter().enumerate() {
            if let PathChange::Moved { from, .. } = change {
                places.entry(from).or_default().push(index);
            }
        }
        Moves { changes: &self.0, places }
    }

    pub(super) fn is_empty(&self) -> bool { self.0.is_empty() }

    pub(super) fn append(&mut self, other: Self) { self.0.extend(other.0); }

    pub(super) fn record_move(&mut self, from: &Path, to: &Path) {
        self.0.push(PathChange::Moved { from: from.to_owned(), to: to.to_owned() });
    }

    pub(super) fn iter(&self) -> impl Iterator<Item = &PathChange> { self.0.iter() }

    pub(super) fn touched(&self, root: &Path) -> bool {
        let overlaps = |path: &Path| path.starts_with(root) || root.starts_with(path);
        self.0.iter().any(|change| match change {
            PathChange::Moved { from, to } => overlaps(from) || overlaps(to),
            PathChange::Removed(path) | PathChange::Updated(path) => overlaps(path),
        })
    }

    pub(super) fn restored_paths(&self) -> impl Iterator<Item = &Path> {
        self.0.iter().filter_map(|change| match change {
            PathChange::Moved { to, .. } | PathChange::Updated(to) => Some(to.as_path()),
            PathChange::Removed(_) => None,
        })
    }

    pub(super) fn current_path(&self, mut path: PathBuf) -> Option<PathBuf> {
        for change in &self.0 {
            match change {
                PathChange::Moved { from, to } => { redirect_path(&mut path, from, to); }
                PathChange::Removed(removed) if path.starts_with(removed) => return None,
                _ => {}
            }
        }
        Some(path)
    }

    pub(super) fn retarget_references(&self, paths: &mut Vec<PathBuf>) -> bool {
        let mut changed = false;
        for path in paths.iter_mut() {
            changed |= self.follow_moves(path);
        }
        if changed {
            let mut seen = HashSet::new();
            paths.retain(|path| seen.insert(path.clone()));
        }
        changed
    }

    pub(super) fn follow_moves(&self, path: &mut PathBuf) -> bool {
        let mut changed = false;
        for change in &self.0 {
            if let PathChange::Moved { from, to } = change {
                changed |= redirect_path(path, from, to);
            }
        }
        changed
    }
}

fn redirect_path(path: &mut PathBuf, from: &Path, to: &Path) -> bool {
    let Some(destination) = relocated_path(path, from, to) else { return false; };
    *path = destination;
    true
}

pub(super) fn relocated_path(path: &Path, from: &Path, to: &Path) -> Option<PathBuf> {
    let relative = path.strip_prefix(from).ok()?;
    Some(if relative.as_os_str().is_empty() { to.to_path_buf() } else { to.join(relative) })
}

impl History {
    pub(super) fn unavailable(&self) -> Option<&'static str> {
        self.groups.is_empty().then_some(self.unavailable.unwrap_or("Brak operacji plikowej do cofnięcia"))
    }

    pub(super) fn record(&mut self, kind: Kind, entries: Vec<UndoStep>, committed: usize) {
        if committed == 0 { return; }
        if entries.len() != committed {
            self.stop_at(match kind {
                Kind::Rename => "Ostatniej zmiany nazwy nie można cofnąć w tej lokalizacji",
                Kind::Move => "Ostatniego przeniesienia nie można cofnąć w tej lokalizacji",
                Kind::ArchiveMove => "Ostatniego przeniesienia z archiwum nie można cofnąć w tej lokalizacji",
                Kind::ArchiveFolder | Kind::ArchiveDelete | Kind::CopyIntoArchive | Kind::MoveIntoArchive => {
                    "Ostatniej operacji na archiwum nie można cofnąć w tej lokalizacji"
                }
                Kind::Copy => "Ostatniego kopiowania nie można cofnąć w tej lokalizacji",
                Kind::Recycle => "Ostatniego przeniesienia do Kosza nie można cofnąć. Otwórz Kosz Windows, aby sprawdzić dostępne pozycje",
                Kind::CreateFile | Kind::CreateFolder => "Ostatniego utworzenia pliku lub folderu nie można cofnąć w tej lokalizacji",
            });
            return;
        }
        if self.groups.len() >= HISTORY_LIMIT {
            self.groups.remove(0);
        }
        self.groups.push(Group {
            kind, entries, applied: Vec::new(), wrote_partial_copy: false,
            removed_recent: Vec::new(), reference_collisions: ReferenceCollisions::default(),
        });
    }

    fn stop_at(&mut self, reason: &'static str) {
        self.groups.clear();
        self.unavailable = Some(reason);
    }

    /// The emptied source folder is gone, so its files have no place to return to.
    pub(super) fn record_joined_move(&mut self) {
        self.stop_at("Przeniesienia połączonego z istniejącym folderem nie można cofnąć");
    }

    pub(super) fn record_permanent_deletion(&mut self, changed: bool, uncertain: bool) {
        if changed {
            self.stop_at("Ostatniego trwałego usunięcia nie można cofnąć");
        } else if uncertain {
            self.stop_at("Cofanie jest niedostępne po niepotwierdzonym wyniku trwałego usuwania");
        }
    }

    pub(super) fn remember_moved_references(&mut self, references: impl IntoIterator<Item = (usize, PathBuf)>) {
        let Some(group) = self.groups.last_mut().filter(|group| matches!(group.kind, Kind::Move)) else { return; };
        group.removed_recent.extend(references.into_iter().filter(|(_, path)| {
            group.entries.iter().any(|entry| entry.relocated().is_some_and(|step| path.starts_with(&step.original)))
        }));
    }

    fn update_restored_identities(&mut self, applied: &[UndoStep]) {
        for done in applied {
            for entry in self.groups.iter_mut().flat_map(|group| &mut group.entries) {
                if let Some(done) = done.relocated()
                    && let Some(restored) = &done.restored {
                    if let Some(move_entry) = entry.relocated_mut()
                        && move_entry.current == done.original && move_entry.expected == done.before {
                        move_entry.expected = restored.clone();
                    }
                    if let UndoStep::Created(created) = entry
                        && created.path == done.original && created.identity.same_object(&done.before) {
                        created.identity = restored.clone();
                    }
                }
                if let UndoStep::Replaced(done) = done
                    && let Some(restored) = &done.restored_version {
                    entry.update_restored_version(&done.previous.origin.path, &done.before_replacement, restored);
                }
            }
        }
    }
}

pub(super) enum UndoStep {
    Relocate(Step),
    WebDav(Box<WebDavRelocation>),
    Copy(CopyStep),
    Created(CreatedStep),
    Recycled(RecycleStep),
    Replaced(Box<Replacement>),
    Archive(Box<archive_move::ArchiveRewind>),
    ArchiveSource(Box<archive_incoming::SourceUndo>),
}

impl UndoStep {
    fn add_changes(&self, changes: &mut Changes, already_vacated: Option<&Path>) {
        match self {
            Self::Relocate(step) => changes.record_move(&step.current, &step.original),
            Self::WebDav(_) => {}
            Self::Copy(step) => {
                changes.0.push(PathChange::Removed(step.displayed.clone()));
                if step.current != step.displayed {
                    changes.0.push(PathChange::Removed(step.current.clone()));
                }
            }
            Self::Created(step) => changes.0.push(PathChange::Removed(step.path.clone())),
            Self::Recycled(step) => changes.0.push(PathChange::Updated(step.origin.path.clone())),
            Self::Archive(step) => changes.0.push(PathChange::Updated(step.path.clone())),
            Self::ArchiveSource(step) => changes.0.push(PathChange::Updated(step.source.path.clone())),
            Self::Replaced(step) => {
                let destination = &step.previous.origin.path;
                if already_vacated != Some(destination.as_path())
                    && let Some(moved) = step.published.relocated()
                {
                    changes.record_move(&moved.current, &moved.original);
                }
                changes.0.push(PathChange::Updated(destination.clone()));
            }
        }
    }

    fn counts(&self) -> ItemCounts {
        match self {
            Self::Relocate(step) => step.counts,
            Self::WebDav(_) => ItemCounts { files: 1, directories: 0, bytes: 0 },
            Self::Copy(step) => step.counts,
            Self::Created(_) => ItemCounts::default(),
            Self::Recycled(step) => step.origin.counts,
            Self::Replaced(step) => step.published.counts(),
            Self::Archive(_) | Self::ArchiveSource(_) => ItemCounts::default(),
        }
    }

    fn validate(&self, cancel: &AtomicBool) -> io::Result<()> {
        match self {
            Self::Relocate(step) => step.validate(),
            // A conditional MOVE checks both the source version and the vacant name on the server.
            Self::WebDav(_) => Ok(()),
            Self::Copy(step) => step.validate(cancel),
            Self::Created(step) => step.snapshot(cancel).map(|_| ()),
            Self::Recycled(step) => {
                step.validate_recycled(cancel)?;
                step.validate_vacant()
            }
            Self::Replaced(step) => step.validate(cancel),
            // The archive is checked while holding read handles through its publication.
            Self::Archive(_) => Ok(()),
            Self::ArchiveSource(step) => step.validate(cancel),
        }
    }

    unsafe fn restore(&mut self, progress: &mut ProgressReporter, recovery: Option<&recycle_bin::Recovery>) -> io::Result<OperationResult> {
        match self {
            Self::Relocate(step) => step.restore(progress),
            Self::WebDav(step) => step.restore(progress),
            Self::Copy(step) => step.restore(progress),
            Self::Created(step) => step.restore(progress),
            Self::Recycled(step) => step.restore(progress, recovery.expect("recycle undo opens the Recycle Bin")),
            Self::Replaced(step) => step.restore(progress, recovery.expect("replacement undo opens the Recycle Bin")),
            Self::Archive(step) => step.restore(&progress.cancel_flag),
            Self::ArchiveSource(step) => step.restore(&progress.cancel_flag),
        }
    }

    fn recycled_path(&self) -> Option<&Path> {
        match self {
            Self::Recycled(step) => Some(&step.recycled),
            Self::Replaced(step) => Some(&step.previous.recycled),
            _ => None,
        }
    }

    fn relocated(&self) -> Option<&Step> {
        match self {
            Self::Relocate(step) => Some(step),
            Self::Replaced(step) => step.published.relocated(),
            _ => None,
        }
    }

    fn relocated_mut(&mut self) -> Option<&mut Step> {
        match self {
            Self::Relocate(step) => Some(step),
            Self::Replaced(step) => step.published.relocated_mut(),
            _ => None,
        }
    }

    fn update_restored_version(&mut self, path: &Path, before: &CopySnapshot, restored: &CopySnapshot) {
        match self {
            Self::Copy(step) if step.current == path && &step.snapshot == before => {
                step.snapshot = restored.clone();
            }
            Self::Replaced(step) if !step.vacated && step.previous.origin.path == path => {
                if step.snapshot.as_ref() == Some(before) { step.snapshot = Some(restored.clone()); }
                step.published.update_restored_version(path, before, restored);
            }
            _ => {}
        }
    }

    fn restore_previous(self, backup: ReplacementBackup, snapshot: Option<CopySnapshot>) -> Self {
        Self::Replaced(Box::new(Replacement { published: self, previous: backup.previous,
            before_replacement: backup.before, restored_version: None, snapshot, vacated: false }))
    }
}

pub(super) struct ReplacementBackup {
    pub(super) previous: RecycleStep,
    pub(super) before: CopySnapshot,
}

pub(super) struct Replacement {
    published: UndoStep,
    previous: RecycleStep,
    before_replacement: CopySnapshot,
    restored_version: Option<CopySnapshot>,
    snapshot: Option<CopySnapshot>,
    vacated: bool,
}

impl Replacement {
    fn validate(&self, cancel: &AtomicBool) -> io::Result<()> {
        self.previous.validate_recycled(cancel)?;
        if self.vacated {
            return self.previous.validate_vacant();
        }
        self.published.validate(cancel)?;
        if let Some(snapshot) = &self.snapshot {
            snapshot.verify(&self.previous.origin.path, cancel)?;
        }
        Ok(())
    }

    unsafe fn restore(&mut self, progress: &mut ProgressReporter, recovery: &recycle_bin::Recovery) -> io::Result<OperationResult> {
        self.validate(&progress.cancel_flag)?;
        if !self.vacated {
            let result = self.published.restore(progress, None)?;
            if result != OperationResult::Done { return Ok(result); }
            self.vacated = true;
        }
        // After the new version is safe, finish restoring this pair before canceling the group.
        let finishing = AtomicBool::new(false);
        self.previous.validate_recycled(&finishing)?;
        self.previous.validate_vacant()?;
        self.previous.restore_to_folder(recovery)?;
        if let Some(previous) = &self.previous.snapshot
            && let Ok(restored) = CopySnapshot::read_path(&self.previous.origin.path, &finishing)
            && previous.matches_moved_tree(&restored) {
            self.restored_version = Some(restored);
        }
        Ok(OperationResult::Done)
    }
}

pub(super) struct CreatedStep {
    path: PathBuf,
    parent: LocalPathState,
    identity: LocalPathState,
}

impl CreatedStep {
    pub(super) fn new(path: PathBuf, parent: LocalPathState, identity: LocalPathState) -> Self {
        Self { path, parent, identity }
    }

    fn snapshot(&self, cancel: &AtomicBool) -> io::Result<CopySnapshot> {
        let parent = LocalPathState::read(self.path.parent().unwrap())?;
        if !parent.same_object(&self.parent) {
            return Err(io::Error::other("Folder, w którym utworzono pozycję, został zastąpiony"));
        }
        if !recycle_bin::available(std::slice::from_ref(&self.path)) {
            return Err(io::Error::other("Kosz Windows jest niedostępny dla utworzonej pozycji"));
        }
        CopySnapshot::empty_creation(&self.path, &self.identity, cancel)
    }

    fn restore(&self, progress: &mut ProgressReporter) -> io::Result<OperationResult> {
        let cancel = &progress.cancel_flag;
        let mut snapshot = self.snapshot(cancel)?;
        transfer_io::recycle_unchanged_copy(&self.path, &self.parent, &mut snapshot, cancel, |_| Ok(()))?;
        Ok(OperationResult::Done)
    }
}

pub(super) struct CopyStep {
    current: PathBuf,
    displayed: PathBuf,
    parent: LocalPathState,
    snapshot: CopySnapshot,
    counts: ItemCounts,
    digests: Option<archive_move::FileDigests>,
}

impl CopyStep {
    pub(super) fn capture_parent(target: &Path) -> Option<LocalPathState> {
        let parent = target.parent().filter(|parent| target.is_absolute() && is_local_folder(parent))?;
        let expected = LocalPathState::read(parent).ok()?;
        expected.supports_undo().then_some(expected)
    }

    pub(super) fn published(publication: LocalPublication, displayed_parent: &Path, parent: LocalPathState, counts: ItemCounts) -> Option<UndoStep> {
        Self::from_publication(publication, displayed_parent, parent, counts, None)
    }

    pub(super) fn published_archive(publication: LocalPublication, displayed_parent: &Path, parent: LocalPathState, digests: archive_move::FileDigests) -> Option<UndoStep> {
        Self::from_publication(publication, displayed_parent, parent, ItemCounts::default(), Some(digests))
    }

    fn from_publication(publication: LocalPublication, displayed_parent: &Path, parent: LocalPathState, counts: ItemCounts, digests: Option<archive_move::FileDigests>) -> Option<UndoStep> {
        let displayed = displayed_parent.join(publication.path.file_name()?);
        let step = UndoStep::Copy(Self { current: publication.path, displayed, parent, snapshot: publication.copy?, counts, digests });
        Some(match publication.previous {
            Some(previous) => step.restore_previous(previous, None),
            None => step,
        })
    }

    fn validate(&self, cancel: &AtomicBool) -> io::Result<()> {
        let parent = LocalPathState::read(self.current.parent().unwrap())?;
        if !parent.same_object(&self.parent) {
            return Err(io::Error::other("Folder, w którym zapisano kopię, został zastąpiony"));
        }
        if !recycle_bin::available(std::slice::from_ref(&self.displayed)) {
            return Err(io::Error::other("Kosz Windows jest niedostępny dla tej kopii"));
        }
        self.snapshot.verify(&self.current, cancel)?;
        match &self.digests {
            Some(digests) => archive_move::verify_saved_digests(&self.current, digests, cancel),
            None => Ok(()),
        }
    }

    fn restore(&mut self, progress: &mut ProgressReporter) -> io::Result<OperationResult> {
        let cancel = &progress.cancel_flag;
        let digests = &self.digests;
        // A panel can show the copy under another address of the same folder.
        let _released = panel_watch::release_below(&self.displayed);
        transfer_io::recycle_unchanged_copy(&self.current, &self.parent, &mut self.snapshot, cancel, |path| {
            match digests {
                Some(digests) => archive_move::verify_saved_digests(path, digests, cancel),
                None => Ok(()),
            }
        })?;
        progress.add_counts(self.counts, "Przeniesiono kopię do Kosza.", Some(&self.displayed), None);
        Ok(OperationResult::Done)
    }
}

pub(super) struct Origin {
    path: PathBuf,
    parent: LocalPathState,
    before: LocalPathState,
    counts: ItemCounts,
}

pub(super) fn is_local_folder(path: &Path) -> bool {
    fs::canonicalize(path).is_ok_and(|directory| {
        matches!(directory.components().next(), Some(Component::Prefix(prefix))
            if matches!(prefix.kind(), Prefix::Disk(_) | Prefix::VerbatimDisk(_)))
    })
}

impl Origin {
    pub(super) fn capture(path: &Path, counts: ItemCounts) -> Option<Self> {
        let parent_path = path.parent().filter(|parent| path.is_absolute() && is_local_folder(parent))?;
        let parent = LocalPathState::read(parent_path).ok()?;
        let before = LocalPathState::read(path).ok()?;
        (parent.supports_undo() && before.supports_undo()).then(|| Self { path: path.to_path_buf(), parent, before, counts })
    }

    pub(super) fn unchanged_for_recycle(&self, path: &Path) -> bool {
        path == self.path && path.parent().is_some_and(|folder| {
            LocalPathState::read(folder).is_ok_and(|parent| parent.same_object(&self.parent))
        }) && LocalPathState::read(path).is_ok_and(|current| current == self.before)
    }

    pub(super) fn renamed(self, path: &Path) -> Option<Step> {
        let current = LocalPathState::read(path).ok()?;
        if current != self.before { return None; }
        self.moved(path.to_path_buf(), current)
    }

    pub(super) fn moved(self, path: PathBuf, current: LocalPathState) -> Option<Step> {
        if !current.supports_undo() || !path.parent().is_some_and(is_local_folder) { return None; }
        Some(Step { original: self.path, current: path, original_parent: self.parent, before: self.before,
            expected: current, restored: None, counts: self.counts })
    }

    pub(super) fn moved_publication(self, publication: LocalPublication) -> Option<UndoStep> {
        let step = UndoStep::Relocate(self.moved(publication.path, publication.state)?);
        Some(match publication.previous {
            Some(previous) => step.restore_previous(previous, Some(publication.copy?)),
            None => step,
        })
    }

    pub(super) fn recycled(self, path: PathBuf) -> Option<UndoStep> {
        self.recycled_step(path, None).map(UndoStep::Recycled)
    }

    pub(super) fn recycled_step(self, path: PathBuf, snapshot: Option<CopySnapshot>) -> Option<RecycleStep> {
        let current = LocalPathState::read(&path).ok()?;
        if !current.same_object(&self.before) {
            return None;
        }
        Some(RecycleStep { origin: self, recycled: path, expected: current, snapshot })
    }
}

pub(super) struct RecycleStep {
    origin: Origin,
    recycled: PathBuf,
    expected: LocalPathState,
    snapshot: Option<CopySnapshot>,
}

impl RecycleStep {
    fn validate_recycled(&self, cancel: &AtomicBool) -> io::Result<()> {
        let folder = self.origin.path.parent().unwrap();
        let current = LocalPathState::read(folder)
            .map_err(|error| io::Error::other(format!("Poprzedni folder jest niedostępny. {error}")))?;
        if !current.same_object(&self.origin.parent) {
            return Err(io::Error::other("Poprzedni folder został zastąpiony"));
        }
        let current = LocalPathState::read(&self.recycled).map_err(|error| {
            let message = if error.kind() == io::ErrorKind::NotFound {
                "Pozycji nie ma już w Koszu Windows"
            } else {
                "Nie można sprawdzić pozycji w Koszu Windows"
            };
            io::Error::new(error.kind(), message)
        })?;
        if current != self.expected {
            return Err(io::Error::other("Pozycja w Koszu Windows została zmieniona lub zastąpiona"));
        }
        if let Some(snapshot) = &self.snapshot {
            snapshot.verify(&self.recycled, cancel).map_err(|error| {
                if error.kind() == io::ErrorKind::Interrupted { return error; }
                io::Error::other(format!("Zachowana wersja „{}” w Koszu Windows została zmieniona lub zastąpiona", display_name(&self.origin.path)))
            })?;
        }
        Ok(())
    }

    fn validate_vacant(&self) -> io::Result<()> {
        if transfer_io::path_exists(&self.origin.path)? {
            return Err(io::Error::new(io::ErrorKind::AlreadyExists, format!(
                "Poprzednia nazwa „{}” jest już zajęta", display_name(&self.origin.path)
            )));
        }
        Ok(())
    }

    fn restore(&self, progress: &mut ProgressReporter, recovery: &recycle_bin::Recovery) -> io::Result<OperationResult> {
        self.validate_recycled(&progress.cancel_flag)?;
        self.validate_vacant()?;
        self.restore_to_folder(recovery)?;
        progress.add_counts(self.origin.counts, "Przywrócono pozycję z Kosza Windows.", None, Some(&self.origin.path));
        Ok(OperationResult::Done)
    }

    pub(super) fn recover_before_publication(&self) -> io::Result<()> {
        let finishing = AtomicBool::new(false);
        self.validate_recycled(&finishing)?;
        self.validate_vacant()?;
        let recovery = recycle_bin::Recovery::open(HashSet::from([self.recycled.as_path()]), &finishing)?;
        self.restore_to_folder(&recovery)
    }

    fn restore_to_folder(&self, recovery: &recycle_bin::Recovery) -> io::Result<()> {
        let original = &self.origin.path;
        let folder = transfer_io::open_undo_parent(original.parent().unwrap(), &self.origin.parent)?;
        let target = transfer_io::undo_parent_path(&folder)?;
        recovery.restore(&self.recycled, &target, original.file_name().unwrap(), &self.origin.parent)
    }

    fn is_missing(&self) -> bool {
        LocalPathState::read(self.origin.path.parent().unwrap())
            .is_ok_and(|parent| parent.same_object(&self.origin.parent))
            && self.recycled.try_exists().is_ok_and(|exists| !exists)
    }
}

pub(super) struct Step {
    original: PathBuf,
    current: PathBuf,
    original_parent: LocalPathState,
    before: LocalPathState,
    expected: LocalPathState,
    restored: Option<LocalPathState>,
    counts: ItemCounts,
}

pub(super) fn copy_with_metadata(
    source: &Path, staged: &Path, target: &Path, counts: ItemCounts, progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    progress.update("Przenoszenie danych.", Some(source), Some(target));
    match copy_local_item(source, staged, Some(&progress.cancel_flag), &mut progress.failed) {
        Err(error) if error.kind() == io::ErrorKind::Interrupted && progress.is_canceled() => Ok(OperationResult::Canceled),
        Err(error) => Err(error),
        Ok(()) => {
            progress.add_counts(counts, "Przygotowano przenoszoną pozycję.", Some(source), Some(target));
            Ok(OperationResult::Done)
        }
    }
}

impl Step {
    fn parent(&self) -> &Path {
        self.original.parent().expect("undo only records paths with a parent")
    }

    fn validate(&self) -> io::Result<()> {
        let parent = LocalPathState::read(self.parent())
            .map_err(|error| io::Error::other(format!("Poprzedni folder jest niedostępny. {error}")))?;
        if !parent.same_object(&self.original_parent) {
            return Err(io::Error::other("Poprzedni folder został zastąpiony"));
        }
        self.verify_current()?;
        if transfer_io::path_exists(&self.original)? {
            let case_only = self.current.parent() == self.original.parent()
                && self.current.to_string_lossy().to_lowercase() == self.original.to_string_lossy().to_lowercase()
                && LocalPathState::read(&self.original).is_ok_and(|current| self.expected.same_object(&current));
            if !case_only {
                return Err(io::Error::new(io::ErrorKind::AlreadyExists,
                    format!("Poprzednia nazwa „{}” jest już zajęta", display_name(&self.original))));
            }
        }
        Ok(())
    }

    fn verify_current(&self) -> io::Result<()> {
        let current = LocalPathState::read(&self.current).map_err(|error| {
            io::Error::other(format!("Pozycja „{}” jest niedostępna. {error}", display_name(&self.current)))
        })?;
        if current != self.expected {
            return Err(io::Error::other(format!("Pozycja „{}” została zmieniona lub zastąpiona", display_name(&self.current))));
        }
        Ok(())
    }

    unsafe fn restore(&mut self, progress: &mut ProgressReporter) -> io::Result<OperationResult> {
        self.validate()?;
        if self.expected.same_volume(&self.original_parent) {
            transfer_io::rename_checked_for_undo(&self.current, &self.original, &self.expected, &self.original_parent)?;
            if self.expected != self.before { self.restored = Some(self.expected.clone()); }
            progress.add_counts(self.counts, "Przywrócono pozycję.", Some(&self.current), Some(&self.original));
            return Ok(OperationResult::Done);
        }

        let parent = transfer_io::open_undo_parent(self.parent(), &self.original_parent)?;
        let target = transfer_io::undo_parent_path(&parent)?.join(self.original.file_name().unwrap());
        let source = MoveSourceSnapshot::capture(None, &self.current)?;
        if !source.can_copy_for_undo() {
            return Err(io::Error::other("Cofanie między dyskami wymaga zwykłych plików i folderów, bez dowiązań"));
        }
        self.verify_current()?;
        let (result, publication) = transfer_io::stage_local_item_with_mode(&target, progress, LocalCopyMode::RequireVacant,
            |staged, progress| {
                let result = copy_with_metadata(&self.current, staged, &self.original, self.counts, progress)?;
                if result == OperationResult::Done {
                    self.verify_current()?;
                    if MoveSourceSnapshot::capture(None, &self.current)? != source {
                        return Err(io::Error::other("Pozycja zmieniła się podczas cofania"));
                    }
                }
                Ok(result)
            },
        )?;
        if result == OperationResult::Done {
            finish_local_move_from_copy(&self.current, &self.original, &source, progress)?;
            self.restored = publication.map(|publication| publication.state);
        }
        Ok(result)
    }
}

pub(super) struct WebDavRelocation {
    server: NetworkResource,
    original: PathBuf,
    current: PathBuf,
    tag: String,
}

impl WebDavRelocation {
    pub(super) fn apply(
        session: &HttpSession,
        server: &NetworkResource,
        source: &Path,
        destination: &Path,
        canceled: &AtomicBool,
    ) -> io::Result<Option<UndoStep>> {
        let tag = session.webdav_file_tag(source).ok().flatten();
        if canceled.load(Ordering::Relaxed) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        session.move_without_overwrite_if_match(source, destination, tag.as_deref())?;

        // A server can generate a different tag after MOVE. Only retain a version
        // we can relate to the source used in the conditional request.
        let tag = tag.filter(|tag| session.webdav_file_tag(destination).ok().flatten().as_ref() == Some(tag));
        Ok(tag.map(|tag| UndoStep::WebDav(Box::new(Self {
            server: server.clone(),
            original: source.to_path_buf(),
            current: destination.to_path_buf(),
            tag,
        }))))
    }

    pub(super) fn restore(&self, progress: &mut ProgressReporter) -> io::Result<OperationResult> {
        if progress.is_canceled() {
            return Ok(OperationResult::Canceled);
        }
        let session = HttpSession::new(self.server.clone())?;
        session.move_without_overwrite_if_match(&self.current, &self.original, Some(&self.tag))
            .map_err(|error| io::Error::new(error.kind(), format!(
                "Nie przywrócono ścieżki „{}” dla pliku „{}”. {error}",
                remote_shell_path(&self.original), display_name(&self.current),
            )))?;
        Ok(OperationResult::Done)
    }
}

struct Group {
    kind: Kind,
    entries: Vec<UndoStep>,
    applied: Vec<UndoStep>,
    wrote_partial_copy: bool,
    removed_recent: Vec<(usize, PathBuf)>,
    reference_collisions: ReferenceCollisions,
}

impl Group {
    fn has_vacated_replacement(&self) -> bool {
        self.entries.iter().any(|entry| matches!(entry, UndoStep::Replaced(step) if step.vacated))
    }

    unsafe fn restore(&mut self, progress: &mut ProgressReporter) -> io::Result<OperationResult> {
        self.wrote_partial_copy = false;
        for step in &self.entries {
            if progress.is_canceled() { return Ok(OperationResult::Canceled); }
            if let Err(error) = step.validate(&progress.cancel_flag) {
                if error.kind() == io::ErrorKind::Interrupted && progress.is_canceled() {
                    return Ok(OperationResult::Canceled);
                }
                return Err(error);
            }
        }
        let paths: HashSet<_> = self.entries.iter().filter_map(UndoStep::recycled_path).collect();
        let recovery = if !paths.is_empty() {
            match recycle_bin::Recovery::open(paths, &progress.cancel_flag) {
                Ok(recovery) => Some(recovery),
                Err(error) if error.kind() == io::ErrorKind::Interrupted && progress.is_canceled() => return Ok(OperationResult::Canceled),
                Err(error) => return Err(error),
            }
        } else {
            None
        };
        let mut archive_version = match self.entries.iter().find_map(|step| match step {
            UndoStep::Archive(step) => Some(step),
            _ => None,
        }) {
            Some(step) => match step.prepare_restore(&progress.cancel_flag) {
                Ok(prepared) => Some(prepared),
                Err(error) if error.kind() == io::ErrorKind::Interrupted && progress.is_canceled() => {
                    return Ok(OperationResult::Canceled);
                }
                Err(error) => return Err(error),
            },
            None => None,
        };
        while let Some(step) = self.entries.last_mut() {
            if progress.is_canceled() { return Ok(OperationResult::Canceled); }
            let restored = match step {
                UndoStep::Archive(step) => step.restore_prepared(archive_version.take().unwrap(), &progress.cancel_flag),
                _ => step.restore(progress, recovery.as_ref()),
            };
            match restored {
                Ok(OperationResult::Done) => self.applied.push(self.entries.pop().unwrap()),
                Ok(other) => return Ok(other),
                Err(error) if error.kind() == io::ErrorKind::Interrupted && progress.is_canceled() => return Ok(OperationResult::Canceled),
                Err(error) => {
                    self.wrote_partial_copy = progress.partial_move_destination.take().is_some();
                    return Err(error);
                }
            }
        }
        Ok(OperationResult::Done)
    }
}

impl AppState {
    pub(super) unsafe fn update_local_file_references(&mut self, moves: &[(PathBuf, PathBuf)], undoable: bool) {
        if moves.is_empty() { return; }
        let previous_favorites = self.settings.favorites.clone();
        let previous_deferred = self.settings.deferred_files.clone();
        let mut collisions = ReferenceCollisions::default();
        let mut favorites_changed = false;
        let mut deferred_changed = false;
        for (from, to) in moves {
            let (changed, collision) = self.settings.favorites.follow_local_move(from, to);
            favorites_changed |= changed;
            collisions.favorites.extend(collision);
            let (changed, collision) = self.settings.deferred_files.follow_move(from, to);
            deferred_changed |= changed;
            collisions.deferred.extend(collision);
        }
        if (favorites_changed || deferred_changed) && let Err(error) = self.save_settings() {
            self.settings.favorites = previous_favorites;
            self.settings.deferred_files = previous_deferred;
            self.report_error(format!("Nie udało się zaktualizować ścieżek w Ulubionych lub Odłożonych plikach. {error}"));
            return;
        }
        if undoable && let Some(group) = self.file_undo.groups.last_mut() {
            group.reference_collisions = collisions;
        }
        if favorites_changed {
            self.refresh_favorite_panels();
        }
    }

    pub(super) unsafe fn undo_file_operation(&mut self) -> Changes {
        let Some(group) = self.file_undo.groups.pop() else { return Changes::default(); };
        let kind = group.kind;
        let already_vacated = group.entries.last().and_then(|entry| match entry {
            UndoStep::Replaced(step) if step.vacated => Some(step.previous.origin.path.clone()),
            _ => None,
        });
        let counts = group.entries.iter().map(UndoStep::counts).fold(ItemCounts::default(), ItemCounts::added);
        let group = Arc::new(Mutex::new(group));
        let task = group.clone();
        let outcome = run_progress_dialog(self.hwnd, kind.caption(), vec![kind.caption().to_owned()], Some(&self.nvda),
            ProgressDialogOptions { auto_close_on_retryable_error: false, ..ProgressDialogOptions::file_transfer() },
            move |window, sender, canceled, conflicts| {
                let mut progress = ProgressReporter::new(sender, window, canceled, "cofanie", counts, conflicts);
                let mut task = task.lock().unwrap_or_else(std::sync::PoisonError::into_inner);
                match task.restore(&mut progress) {
                    Ok(OperationResult::Done) => progress.finish(kind.success(has_replacements(&task.applied)), String::new(), WorkerOutcome::Success),
                    Ok(_) => progress.finish("Cofanie anulowane", String::new(), WorkerOutcome::Canceled),
                    Err(error) => {
                        if matches!(task.kind, Kind::Recycle) && error.kind() == io::ErrorKind::NotFound {
                            task.entries.retain(|entry| !matches!(entry, UndoStep::Recycled(step) if step.is_missing()));
                        }
                        let prefix = if task.applied.is_empty() && !task.has_vacated_replacement() { "Nie można cofnąć operacji" } else { "Cofnięto część operacji" };
                        let message = format!("{prefix}. {error}");
                        progress.finish(&message, message.clone(), WorkerOutcome::Error(message.clone()));
                    }
                }
            },
        );
        let mut group = match Arc::try_unwrap(group) {
            Ok(group) => group.into_inner().unwrap_or_else(std::sync::PoisonError::into_inner),
            Err(_) => unreachable!("worker is joined before returning from the dialog"),
        };
        let applied = std::mem::take(&mut group.applied);
        let partial = group.has_vacated_replacement() || (!group.entries.is_empty() && !applied.is_empty());
        self.file_undo.update_restored_identities(&applied);
        let incomplete = group.entries.last().filter(|entry| group.wrote_partial_copy
            || matches!(entry, UndoStep::Replaced(step) if step.vacated));
        let mut changes = Changes::default();
        for step in &applied {
            step.add_changes(&mut changes, already_vacated.as_deref());
        }
        if let Some(step) = incomplete {
            if let UndoStep::Replaced(replacement) = step
                && replacement.vacated
                && already_vacated.as_ref() != Some(&replacement.previous.origin.path)
            {
                replacement.published.add_changes(&mut changes, None);
            } else if group.wrote_partial_copy && let Some(moved) = step.relocated() {
                changes.0.push(PathChange::Updated(moved.original.clone()));
            }
        }
        let reloaded = self.retarget_local_panels(&changes);
        self.refresh_after_undo(&applied, incomplete, reloaded);
        let mut restored_recent = Vec::new();
        group.removed_recent.retain(|(index, path)| {
            if changes.iter().any(|change| matches!(change, PathChange::Moved { to, .. } if path.starts_with(to))) {
                restored_recent.push((*index, path.clone()));
                false
            } else {
                true
            }
        });
        self.retarget_file_references_after_undo(&changes, restored_recent, &mut group.reference_collisions);
        if !group.entries.is_empty() {
            self.file_undo.groups.push(group);
        }
        match outcome {
            Ok(WorkerOutcome::Success) => self.notify_result(kind.success(has_replacements(&applied))),
            Ok(WorkerOutcome::Canceled) if partial => self.notify_result("Anulowano. Cofnięto część operacji"),
            Ok(WorkerOutcome::Canceled) => self.notify_result("anulowano"),
            Err(error) => self.report_error(error),
            _ => {}
        }
        changes
    }

    unsafe fn retarget_file_references_after_undo(
        &mut self,
        changes: &Changes,
        restored_recent: Vec<(usize, PathBuf)>,
        collisions: &mut ReferenceCollisions,
    ) {
        if !changes.iter().any(|change| matches!(change, PathChange::Moved { .. })) { return; }
        let previous_recent = self.settings.recent_files.clone();
        let previous_deferred = self.settings.deferred_files.clone();
        let previous_favorites = self.settings.favorites.clone();
        let recent_changed = self.settings.recent_files.retarget_after_undo(changes);
        let recent_restored = self.settings.recent_files.restore_moved_references(restored_recent);
        let deferred_changed = self.settings.deferred_files.retarget_after_undo(changes, &mut collisions.deferred);
        let favorites_changed = self.settings.favorites.retarget_after_undo(changes, &mut collisions.favorites);
        if (recent_changed || recent_restored || deferred_changed || favorites_changed) && let Err(error) = self.save_settings() {
            self.settings.recent_files = previous_recent;
            self.settings.deferred_files = previous_deferred;
            self.settings.favorites = previous_favorites;
            self.report_error(format!("Nie udało się przywrócić ścieżek w historii, Ulubionych lub Odłożonych plikach. {error}"));
        } else if favorites_changed {
            self.refresh_favorite_panels();
        }
    }

    unsafe fn refresh_after_undo(&mut self, applied: &[UndoStep], incomplete: Option<&UndoStep>, reloaded: [bool; 2]) {
        for (index, already_loaded) in reloaded.into_iter().enumerate() {
            if already_loaded { continue; }
            if matches!(self.panels[index].location, PanelLocation::Remote(_)) {
                self.refresh_webdav_panel_after_moves(index, applied.iter().filter_map(|step| match step {
                    UndoStep::WebDav(step) => Some((&step.server, step.current.as_path(), step.original.as_path())),
                    _ => None,
                }));
                continue;
            }
            let panel = &mut self.panels[index];
            // The panel can show a folder or an archive inside a copy that is gone now.
            let removed = applied.iter().flat_map(|step| match step {
                UndoStep::Created(step) => [Some(&step.path), None],
                UndoStep::Copy(step) => [Some(&step.displayed), Some(&step.current)],
                _ => [None, None],
            }).flatten();
            if !panel.is_search_active()
                && let Some(parent) = removed.filter(|path| panel.is_within(path))
                    .min_by_key(|path| path.components().count()).and_then(|path| path.parent())
            {
                panel.location = PanelLocation::Filesystem(parent.to_path_buf());
                panel.last_filesystem_path = parent.to_path_buf();
                if let Err(error) = self.refresh_panel_after_mutation(index, None) {
                    self.report_error(error);
                }
                continue;
            }
            if let PanelLocation::Archive(archive) = &panel.location {
                if let Some(step) = applied.iter().find_map(|step| match step {
                    UndoStep::Archive(step) if archive_write_path(&archive.archive_path).is_ok_and(|path| path == step.path) => Some(step),
                    _ => None,
                }) {
                    let mut preferred = step.rename.as_ref()
                        .and_then(|(old, new)| self.retarget_archive_panel(index, new, old));
                    if let Some(created) = &step.created_folder {
                        self.leave_removed_archive_folder(index, created);
                    }
                    if matches!(&self.panels[index].location, PanelLocation::Archive(archive)
                        if step.first_member.parent() == Some(archive.inside_path.as_path()))
                    {
                        preferred = Some(step.first_member.clone());
                    }
                    self.start_panel_load(index, preferred);
                }
                continue;
            }
            let PanelLocation::Filesystem(folder) = &panel.location else { continue; };
            let search = panel.search_state.as_ref();
            let visible = |path: &Path| search.map_or_else(
                || path.parent() == Some(folder.as_path()), |s| s.definition.contains(path),
            );
            let mut relevant = false;
            let mut preferred = None;
            for step in applied {
                match step {
                    UndoStep::Relocate(step) => {
                        let in_folder = visible(&step.original);
                        if in_folder { preferred = Some(step.original.clone()); }
                        relevant |= in_folder || visible(&step.current);
                        if panel.marked.remove(&step.current) && in_folder {
                            panel.marked.insert(step.original.clone());
                        }
                    }
                    UndoStep::Copy(step) => {
                        relevant |= visible(&step.displayed) || visible(&step.current);
                        panel.marked.remove(&step.displayed);
                        panel.marked.remove(&step.current);
                    }
                    UndoStep::Created(step) => {
                        relevant |= visible(&step.path);
                        panel.marked.remove(&step.path);
                    }
                    UndoStep::Recycled(step) => {
                        if visible(&step.origin.path) {
                            preferred = Some(step.origin.path.clone());
                            relevant = true;
                        }
                    }
                    UndoStep::Replaced(step) => {
                        if let Some(moved) = step.published.relocated()
                            && visible(&moved.original) {
                            preferred = Some(moved.original.clone());
                            relevant = true;
                        }
                        let destination = &step.previous.origin.path;
                        if visible(destination) {
                            preferred = Some(destination.clone());
                            panel.marked.remove(destination);
                            relevant = true;
                        }
                    }
                    UndoStep::Archive(step) => relevant |= visible(&step.path),
                    UndoStep::ArchiveSource(step) => {
                        if visible(&step.source.path) {
                            preferred = Some(step.source.path.clone());
                            relevant = true;
                        }
                    }
                    UndoStep::WebDav(_) => {}
                }
            }
            if let Some(incomplete) = incomplete {
                if let Some(step) = incomplete.relocated() {
                    relevant |= visible(&step.original) || visible(&step.current);
                }
                if let UndoStep::Replaced(step) = incomplete {
                    relevant |= visible(&step.previous.origin.path);
                }
            }
            if relevant && let Err(error) = self.refresh_panel_after_mutation(index, preferred) {
                self.report_error(error);
            }
        }
    }

    pub(super) unsafe fn refresh_webdav_after_rename(&mut self, server: &NetworkResource, from: &Path, to: &Path) {
        for index in 0..self.panels.len() {
            self.refresh_webdav_panel_after_moves(index, std::iter::once((server, from, to)));
        }
    }

    unsafe fn refresh_webdav_panel_after_moves<'a>(
        &mut self,
        index: usize,
        moves: impl Iterator<Item = (&'a NetworkResource, &'a Path, &'a Path)>,
    ) {
        let panel = &mut self.panels[index];
        let PanelLocation::Remote(remote) = &panel.location else { return; };
        let key = remote.resource.stable_key();
        let mut preferred = panel.selected_entry().and_then(|entry| entry.path.clone());
        let mut relevant = false;
        for (resource, from, to) in moves {
            if resource.protocol != NetworkProtocol::WebDav || resource.stable_key() != key { continue; }
            let source_here = remote_parent_path(from).as_deref() == Some(remote.path.as_path());
            let destination_here = remote_parent_path(to).as_deref() == Some(remote.path.as_path());
            relevant |= source_here || destination_here;
            if source_here && panel.marked.remove(from) && destination_here {
                panel.marked.insert(to.to_path_buf());
            }
            if destination_here && (index == self.active_panel || preferred.as_deref() == Some(from)) {
                preferred = Some(to.to_path_buf());
            }
        }
        if relevant && let Err(error) = self.refresh_panel_after_mutation(index, preferred) {
            self.report_error(error);
        }
    }
}

fn has_replacements(steps: &[UndoStep]) -> bool {
    steps.iter().any(|step| matches!(step, UndoStep::Replaced(_)))
}

#[cfg(test)]
mod tests {
    #[test]
    fn permanent_deletion_stops_undo_at_the_last_recorded_change() {
        use file_creation::{Item, create};
        let root = setup("undo-permanent-delete");
        let previous = root.join("Poprzednia operacja.txt");
        let new = root.join("Nowa operacja.txt");
        let mut history = History::default();
        history.record(Kind::CreateFile, vec![create(&previous, Item::TextFile).unwrap().unwrap()], 1);
        history.record_permanent_deletion(false, false);
        assert!(history.unavailable().is_none());
        history.record_permanent_deletion(true, false);
        assert_eq!(history.unavailable(), Some("Ostatniego trwałego usunięcia nie można cofnąć"));
        history.record(Kind::CreateFile, vec![create(&new, Item::TextFile).unwrap().unwrap()], 1);
        assert!(history.unavailable().is_none());
        assert_eq!(history.groups.len(), 1);
        history.record_permanent_deletion(false, true);
        assert_eq!(history.unavailable(), Some("Cofanie jest niedostępne po niepotwierdzonym wyniku trwałego usuwania"));
        assert!(previous.is_file() && new.is_file());
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn creation_receipts_reject_data_and_replacements_under_the_same_name() {
        use super::*;
        use file_creation::{Item, create};
        let parent = unique_temp_file_path("AmigaFmTests", "cofanie-tworzenia").unwrap();
        fs::create_dir(&parent).unwrap();
        let file = parent.join("Notatka Ł.txt");
        let folder = parent.join("Nowy katalog");
        let cancel = AtomicBool::new(false);
        let UndoStep::Created(file_step) = create(&file, Item::TextFile).unwrap().unwrap() else { panic!("expected file creation") };
        let UndoStep::Created(folder_step) = create(&folder, Item::Folder).unwrap().unwrap() else { panic!("expected folder creation") };
        let check_file = || CopySnapshot::empty_creation(&file, &file_step.identity, &cancel);
        let check_folder = || CopySnapshot::empty_creation(&folder, &folder_step.identity, &cancel);
        assert!(check_file().is_ok() && check_folder().is_ok());

        assert_eq!(create(&folder, Item::Folder).err().unwrap().kind(), io::ErrorKind::AlreadyExists);
        let child = folder.join("Inny plik.txt");
        fs::write(&child, b"new data").unwrap();
        assert!(check_folder().err().unwrap().to_string().contains("nie jest już pusty"));
        fs::remove_file(child).unwrap();
        assert!(check_folder().is_ok());

        fs::write(&file, b"new data").unwrap();
        assert!(check_file().err().unwrap().to_string().contains("nie jest już pusty"));
        fs::write(&file, []).unwrap();
        let stream = parent.join("Notatka Ł.txt:added");
        fs::write(&stream, b"extra data").unwrap();
        assert!(check_file().err().unwrap().to_string().contains("dodatkowe dane"));
        let moved = parent.join("Ta sama notatka.txt");
        fs::rename(&file, &moved).unwrap();
        fs::write(&file, []).unwrap();
        assert!(check_file().err().unwrap().to_string().contains("zastąpiona"));
        assert_eq!(fs::read(parent.join("Ta sama notatka.txt:added")).unwrap(), b"extra data");

        fs::remove_file(file).unwrap();
        fs::remove_file(moved).unwrap();
        fs::remove_dir(folder).unwrap();
        fs::remove_dir(parent).unwrap();
    }

    #[test]
    fn undo_rebases_entries_inside_a_moved_folder_and_keeps_distinct_references() {
        use super::*;
        let from = PathBuf::from(r"D:\Po operacji");
        let to = PathBuf::from(r"C:\Pierwotny");
        let copied = PathBuf::from(r"C:\Tymczasowa kopia");
        let changes = Changes(vec![
            PathChange::Moved { from: from.clone(), to: to.clone() },
            PathChange::Removed(copied.clone()),
        ]);
        let child = from.join("Łódź.md");
        let restored = to.join("Łódź.md");
        assert_eq!(changes.current_path(child.clone()), Some(restored.clone()));
        assert_eq!(changes.current_path(from.clone()), Some(to.clone()));
        assert!(changes.current_path(copied.join("Potomek")).is_none());
        assert!(changes.touched(&to) && changes.touched(&from));
        assert!(!changes.touched(Path::new(r"D:\Po operacji2")));
        let mut refs = vec![child, restored.clone(), copied.clone()];
        assert!(changes.retarget_references(&mut refs));
        assert_eq!(refs, [restored, copied]);
    }

    use super::*;

    fn setup(label: &str) -> PathBuf {
        let root = unique_temp_file_path("AmigaFmTests", label).unwrap();
        fs::create_dir(&root).unwrap();
        root
    }

    fn reporter(choice: Option<ConflictChoice>) -> ProgressReporter {
        let (sender, _) = mpsc::channel();
        let (answer, answers) = mpsc::channel();
        if let Some(choice) = choice { answer.send(choice).unwrap(); }
        ProgressReporter::new(sender, null_mut(), Arc::new(AtomicBool::new(false)), "cofanie", ItemCounts::default(), answers)
    }

    #[test]
    #[ignore = "requires an accessible Windows Recycle Bin on the test volume"]
    fn recycle_undo_preserves_a_new_occupant_then_restores_exact_objects() {
        let root = setup("undo-recycle");
        let file = root.join("Źródło.txt");
        let folder = root.join("Katalog próbny");
        let child = folder.join("Zawartość.txt");
        fs::write(&file, "oryginał").unwrap();
        fs::create_dir(&folder).unwrap();
        fs::write(&child, "treść w folderze").unwrap();
        let before = LocalPathState::read(&file).unwrap();
        let bin = recycle_bin::RecycleBin::open().unwrap();
        let record = |path: &Path| {
            let origin = Origin::capture(path, ItemCounts::default()).unwrap();
            let recycle_path = bin.recycle_with_path(path).unwrap().unwrap();
            origin.recycled(recycle_path).unwrap()
        };
        let mut group = Group {
            kind: Kind::Recycle,
            entries: vec![record(&file), record(&folder)],
            applied: Vec::new(),
            wrote_partial_copy: false,
            removed_recent: Vec::new(),
            reference_collisions: ReferenceCollisions::default(),
        };
        fs::write(&file, "nowy plik").unwrap();
        let error = unsafe { group.restore(&mut reporter(None)) }.err().expect("expected a collision");
        assert_eq!(error.kind(), io::ErrorKind::AlreadyExists);
        assert_eq!(fs::read_to_string(&file).unwrap(), "nowy plik");
        assert!(!folder.exists() && group.applied.is_empty());
        fs::rename(&file, root.join("Nowy plik.txt")).unwrap();
        assert!(unsafe { group.restore(&mut reporter(None)) }.unwrap() == OperationResult::Done);
        assert!(group.entries.is_empty() && group.applied.len() == 2);
        assert_eq!(fs::read_to_string(&file).unwrap(), "oryginał");
        assert_eq!(fs::read_to_string(&child).unwrap(), "treść w folderze");
        assert!(LocalPathState::read(&file).unwrap() == before);
        for path in [file, child, root.join("Nowy plik.txt")] {
            fs::remove_file(path).unwrap();
        }
        fs::remove_dir(folder).unwrap();
        fs::remove_dir(root).unwrap();
    }

    #[test]
    fn undo_uses_the_same_file_and_restores_a_case_only_rename() {
        let root = setup("undo-case");
        let original = root.join("Próba.TXT");
        let current = root.join("próba.txt");
        fs::write(&original, b"contents").unwrap();
        let origin = Origin::capture(&original, ItemCounts::default()).unwrap();
        transfer_io::rename_new(&original, &current).unwrap();
        let mut step = origin.renamed(&current).unwrap();
        assert!(unsafe { step.restore(&mut reporter(None)) }.unwrap() == OperationResult::Done);
        assert_eq!(fs::read(&original).unwrap(), b"contents");
        assert_eq!(fs::read_dir(&root).unwrap().next().unwrap().unwrap().path(), original);
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn undo_preserves_an_occupied_name_and_rejects_a_modified_file() {
        let root = setup("undo-occupation");
        let original = root.join("Pierwotna.txt");
        let current = root.join("Po zmianie.txt");
        fs::write(&original, b"initial").unwrap();
        let origin = Origin::capture(&original, ItemCounts::default()).unwrap();
        transfer_io::rename_new(&original, &current).unwrap();
        let step = origin.renamed(&current).unwrap();
        step.validate().unwrap();
        fs::write(&original, b"unrelated").unwrap();
        assert!(transfer_io::rename_checked_for_undo(&step.current, &step.original, &step.expected, &step.original_parent).is_err());
        assert_eq!(fs::read(&original).unwrap(), b"unrelated");
        assert_eq!(fs::read(&current).unwrap(), b"initial");
        fs::remove_file(&original).unwrap();
        fs::write(&current, b"the contents changed after the rename").unwrap();
        assert!(step.validate().unwrap_err().to_string().contains("została zmieniona"));
        assert!(!original.try_exists().unwrap());
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn undo_moves_the_numbered_copy_back_and_keeps_the_old_target() {
        let root = setup("undo-numbered");
        let from = root.join("Źródło");
        let to = root.join("Cel");
        fs::create_dir(&from).unwrap();
        fs::create_dir(&to).unwrap();
        let original = from.join("plik.txt");
        let occupied = to.join("plik.txt");
        fs::write(&original, b"new data").unwrap();
        fs::write(&occupied, b"old data").unwrap();
        let mut progress = reporter(Some(ConflictChoice::KeepBoth));
        let mut record = None;
        let counts = summarize_path(&original).unwrap();
        assert!(unsafe { move_item(&original, &occupied, counts, &mut progress, Some(&mut record)) }.unwrap() == OperationResult::Done);
        let UndoStep::Relocate(mut step) = record.unwrap() else { panic!("expected a move record") };
        assert_eq!(step.current, to.join("plik (2).txt"));
        assert!(unsafe { step.restore(&mut reporter(None)) }.unwrap() == OperationResult::Done);
        assert_eq!(fs::read(&original).unwrap(), b"new data");
        assert_eq!(fs::read(&occupied).unwrap(), b"old data");
        assert!(!step.current.try_exists().unwrap());
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    #[ignore = "requires the Windows Recycle Bin and NTFS"]
    fn copy_undo_is_not_blocked_by_a_panel_inside_the_copy() {
        let root = setup("undo-copy-watched");
        let (source, target) = (root.join("Album"), root.join("Kopia"));
        fs::create_dir_all(source.join("CD1")).unwrap();
        fs::write(source.join("CD1").join("1.txt"), b"song").unwrap();
        let (_, undo) = unsafe { copy_item(&source, &target, &root, summarize_path(&source).unwrap(), &mut reporter(None)) }.unwrap();
        let UndoStep::Copy(mut step) = undo.unwrap() else { panic!("expected a copy record") };
        let token = Arc::new(panel_watch::LoadToken::new(PanelSort::default()));
        let (stop, watched) = (token.clone(), target.join("CD1"));
        let (ready, started) = mpsc::channel();
        let task = thread::spawn(move || {
            let watch = panel_watch::Watch::open(&watched).expect("local folder");
            ready.send(()).unwrap();
            watch.run(&stop, null_mut(), false, false, |_, _| true);
        });
        started.recv_timeout(Duration::from_secs(20)).unwrap();
        assert_eq!(fs::rename(&target, root.join("Inna")).unwrap_err().kind(), io::ErrorKind::PermissionDenied);
        // Stop after the copy has left its place, so that nothing goes to the real Recycle Bin.
        let error = transfer_io::recycle_unchanged_copy(&step.current, &step.parent, &mut step.snapshot, &AtomicBool::new(false),
            |path| if path == target { Ok(()) } else { Err(io::Error::other("przeniesiono")) }).unwrap_err();
        assert_eq!(error.to_string(), "przeniesiono");
        assert_eq!(fs::read(target.join("CD1").join("1.txt")).unwrap(), b"song");
        token.cancel();
        task.join().unwrap();
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn panels_inside_an_undone_copy_return_to_its_folder() {
        let root = setup("undo-copy-panels");
        let (source, target) = (root.join("Album"), root.join("Kopia"));
        fs::create_dir_all(source.join("CD1")).unwrap();
        let (_, undo) = unsafe { copy_item(&source, &target, &root, summarize_path(&source).unwrap(), &mut reporter(None)) }.unwrap();
        let step = undo.unwrap();
        fs::remove_dir_all(&target).unwrap();
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        unsafe {
            let parent = CreateWindowExW(0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 800, 600,
                null_mut(), null_mut(), GetModuleHandleW(null()), null());
            app.hwnd = parent;
            app.create_controls().unwrap();
            app.panels[0].location = PanelLocation::Filesystem(target.join("CD1"));
            app.panels[1].location = PanelLocation::Archive(ArchiveLocation::root(target.join("CD1").join("a.zip")));
            app.refresh_after_undo(std::slice::from_ref(&step), None, [false; 2]);
            for panel in &app.panels {
                assert!(panel.loading);
                assert_eq!(panel.location, PanelLocation::Filesystem(root.clone()));
            }
            app.panels[0].location = PanelLocation::Filesystem(source.clone());
            app.refresh_after_undo(&[step], None, [false, true]);
            assert_eq!(app.panels[0].location, PanelLocation::Filesystem(source));
            app.panels.iter().for_each(|panel| panel.load_cancel.cancel());
            DestroyWindow(parent);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn copy_undo_detects_changes_inside_a_folder_even_if_write_time_is_restored() {
        let root = setup("undo-copy-tree");
        let source = root.join("Źródło");
        let target = root.join("Kopia");
        let name = "Zawartość.txt";
        fs::create_dir(&source).unwrap();
        fs::write(source.join(name), b"initial").unwrap();
        let (result, undo) = unsafe { copy_item(&source, &target, &root, summarize_path(&source).unwrap(), &mut reporter(None)) }.unwrap();
        assert!(result == OperationResult::Done);
        let UndoStep::Copy(step) = undo.unwrap() else { panic!("expected a copy record") };
        let cancel = AtomicBool::new(false);
        step.snapshot.verify(&step.current, &cancel).unwrap();
        let path = target.join(name);
        let changed = fs::OpenOptions::new().write(true).open(&path).unwrap();
        let modified = changed.metadata().unwrap().modified().unwrap();
        std::thread::sleep(Duration::from_millis(32));
        fs::write(&path, b"altered").unwrap();
        changed.set_times(fs::FileTimes::new().set_modified(modified)).unwrap();
        drop(changed);
        assert!(step.snapshot.verify(&step.current, &cancel).unwrap_err().to_string().contains("została zmieniona"));
        assert_eq!(fs::read(path).unwrap(), b"altered");
        assert_eq!(fs::read(source.join(name)).unwrap(), b"initial");
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    #[ignore = "requires an NTFS test directory that supports named streams"]
    fn copy_undo_preserves_named_streams_and_detects_a_change_at_the_same_length() {
        fn stream(base: &Path, suffix: &str) -> PathBuf {
            let mut path = base.as_os_str().to_os_string();
            path.push(suffix);
            PathBuf::from(path)
        }

        let root = setup("undo-ntfs-streams");
        let source = root.join("Źródło");
        let target = root.join("Kopia");
        fs::create_dir(&source).unwrap();
        let file = source.join("Zawartość.txt");
        fs::write(&file, b"visible data").unwrap();
        fs::write(stream(&file, ":Zone.Identifier"), b"[ZoneTransfer]\r\nZoneId=3\r\n").unwrap();
        fs::write(stream(&file, ":Próba"), b"old").unwrap();
        fs::write(stream(&source, ":Dane katalogu"), b"folder marker").unwrap();

        let (result, undo) = unsafe {
            copy_item(&source, &target, &root, summarize_path(&source).unwrap(), &mut reporter(None))
        }.unwrap();
        assert!(result == OperationResult::Done);
        let UndoStep::Copy(step) = undo.unwrap() else { panic!("expected an undo record") };
        let cancel = AtomicBool::new(false);
        step.snapshot.verify(&step.current, &cancel).unwrap();
        let copied = target.join("Zawartość.txt");
        assert_eq!(fs::read(&copied).unwrap(), b"visible data");
        assert_eq!(fs::read(stream(&copied, ":Zone.Identifier")).unwrap(), fs::read(stream(&file, ":Zone.Identifier")).unwrap());
        assert_eq!(fs::read(stream(&target, ":Dane katalogu")).unwrap(), b"folder marker");

        let modified = fs::metadata(&copied).unwrap().modified().unwrap();
        std::thread::sleep(Duration::from_millis(32));
        fs::write(stream(&copied, ":Próba"), b"new").unwrap();
        fs::OpenOptions::new().write(true).open(&copied).unwrap()
            .set_times(fs::FileTimes::new().set_modified(modified)).unwrap();
        assert!(step.snapshot.verify(&step.current, &cancel).unwrap_err().to_string().contains("została zmieniona"));
        assert_eq!(fs::read(stream(&copied, ":Próba")).unwrap(), b"new");
        assert_eq!(fs::read(stream(&file, ":Próba")).unwrap(), b"old");
        let unchanged = root.join("Druga kopia");
        let (result, undo) = unsafe {
            copy_item(&source, &unchanged, &root, summarize_path(&source).unwrap(), &mut reporter(None))
        }.unwrap();
        assert!(result == OperationResult::Done);
        assert!(unsafe { undo.unwrap().restore(&mut reporter(None), None) }.unwrap() == OperationResult::Done);
        assert!(!unchanged.exists());
        fs::remove_file(copied).unwrap();
        fs::remove_file(file).unwrap();
        fs::remove_dir(target).unwrap();
        fs::remove_dir(source).unwrap();
        fs::remove_dir(root).unwrap();
    }

    #[test]
    fn copy_undo_tracks_the_numbered_name() {
        let root = setup("undo-copy-numbered");
        let source = root.join("Źródło.txt");
        let occupied = root.join("Zapisany.txt");
        fs::write(&source, b"source").unwrap();
        fs::write(&occupied, b"old content").unwrap();
        let counts = summarize_path(&source).unwrap();
        let (result, undo) = unsafe { copy_item(&source, &occupied, &root, counts, &mut reporter(Some(ConflictChoice::KeepBoth))) }.unwrap();
        assert!(result == OperationResult::Done);
        let UndoStep::Copy(step) = undo.unwrap() else { panic!("expected a copy record") };
        assert_eq!(step.current, root.join("Zapisany (2).txt"));
        assert_eq!(fs::read(&occupied).unwrap(), b"old content");
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    #[ignore = "requires the Windows Recycle Bin and NTFS"]
    fn replacement_undo_recovers_the_exact_prior_file() {
        for move_mode in [false, true] {
            let root = setup("undo-replacement");
            let from = root.join("Źródło");
            let to = root.join("Cel");
            fs::create_dir(&from).unwrap();
            fs::create_dir(&to).unwrap();
            let original = from.join("Pozycja");
            let occupied = to.join("Pozycja");
            let new_child = if move_mode { original.join("Nowa.txt") } else { original.clone() };
            let old_child = occupied.clone();
            if move_mode {
                fs::create_dir(&original).unwrap();
            }
            fs::write(&new_child, b"new data").unwrap();
            fs::write(&old_child, b"old content").unwrap();
            let mut older_history = History::default();
            let prior_source_name = from.join("Dawna nazwa");
            if move_mode {
                fs::rename(&original, &prior_source_name).unwrap();
                let origin = Origin::capture(&prior_source_name, summarize_path(&prior_source_name).unwrap()).unwrap();
                fs::rename(&prior_source_name, &original).unwrap();
                older_history.record(Kind::Rename, vec![UndoStep::Relocate(origin.renamed(&original).unwrap())], 1);
            }
            let previous = LocalPathState::read(&occupied).unwrap();
            let counts = summarize_path(&original).unwrap();
            let mut progress = reporter(Some(ConflictChoice::Replace));
            let mut undo = None;
            if move_mode {
                assert!(unsafe { move_item(&original, &occupied, counts, &mut progress, Some(&mut undo)) }.unwrap() == OperationResult::Done);
                assert!(!original.exists());
                assert!(occupied.join("Nowa.txt").is_file());
            } else {
                let (result, record) = unsafe { copy_item(&original, &occupied, &to, counts, &mut progress) }.unwrap();
                assert!(result == OperationResult::Done);
                assert_eq!(fs::read(&occupied).unwrap(), b"new data");
                undo = record;
            }
            let entry = undo.expect("expected reversible replacement");
            assert!(matches!(entry, UndoStep::Replaced(_)));
            assert!(previous.same_object(&LocalPathState::read(entry.recycled_path().unwrap()).unwrap()));
            let kind = if move_mode { Kind::Move } else { Kind::Copy };
            let mut group = Group { kind, entries: vec![entry], applied: Vec::new(), wrote_partial_copy: false,
                removed_recent: Vec::new(), reference_collisions: ReferenceCollisions::default() };
            if move_mode {
                fs::create_dir(&original).unwrap();
                let result = unsafe { group.restore(&mut reporter(None)) };
                assert_eq!(result.err().unwrap().kind(), io::ErrorKind::AlreadyExists);
                assert!(occupied.join("Nowa.txt").is_file());
                fs::remove_dir(&original).unwrap();
            } else {
                older_history.groups.push(group);
                let latest = root.join("Najnowsza wersja.txt");
                fs::write(&latest, b"newest data").unwrap();
                let (result, undo) = unsafe {
                    copy_item(&latest, &occupied, &to, counts, &mut reporter(Some(ConflictChoice::Replace)))
                }.unwrap();
                assert!(result == OperationResult::Done);
                assert_eq!(fs::read(&occupied).unwrap(), b"newest data");
                let mut newest = Group { kind, entries: vec![undo.unwrap()], applied: Vec::new(), wrote_partial_copy: false,
                    removed_recent: Vec::new(), reference_collisions: ReferenceCollisions::default() };
                assert!(unsafe { newest.restore(&mut reporter(None)) }.unwrap() == OperationResult::Done);
                assert_eq!(fs::read(&occupied).unwrap(), b"new data");
                older_history.update_restored_identities(&newest.applied);
                group = older_history.groups.pop().unwrap();
            }
            assert!(unsafe { group.restore(&mut reporter(None)) }.unwrap() == OperationResult::Done);
            assert_eq!(fs::read(new_child).unwrap(), b"new data");
            assert_eq!(fs::read(old_child).unwrap(), b"old content");
            assert!(previous.same_object(&LocalPathState::read(&occupied).unwrap()));
            if move_mode {
                older_history.update_restored_identities(&group.applied);
                let mut rename = older_history.groups.pop().unwrap();
                assert!(unsafe { rename.restore(&mut reporter(None)) }.unwrap() == OperationResult::Done);
                assert!(prior_source_name.join("Nowa.txt").is_file());
            }
            fs::remove_dir_all(root).unwrap();
        }
    }
}

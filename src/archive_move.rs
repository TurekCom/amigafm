use std::collections::BTreeMap;
use std::os::windows::fs::OpenOptionsExt;

use sha2::{Digest, Sha256};
use super::transfer_io::{self, CopySnapshot, LocalCopyMode, LocalPathState, LocalPublication};
use super::*;
use windows_sys::Win32::Storage::FileSystem::{
    FILE_ATTRIBUTE_REPARSE_POINT, FILE_FLAG_BACKUP_SEMANTICS, FILE_FLAG_OPEN_REPARSE_POINT,
    FILE_SHARE_DELETE, FILE_SHARE_READ,
};

pub(super) type FileDigests = BTreeMap<PathBuf, [u8; 32]>;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Extracted {
    Directory,
    File(u64),
}

#[derive(Default)]
struct MoveResult {
    saved: usize,
    skipped: usize,
    moved: HashSet<PathBuf>,
    first_saved: Option<PathBuf>,
    undo: Vec<file_undo::UndoStep>,
}

struct Job {
    archive: ArchiveLocation,
    members: Vec<PathBuf>,
    destination: PathBuf,
}

impl AppState {
    pub(super) unsafe fn move_selected_from_archive(&mut self, panel: usize) {
        let PanelLocation::Archive(archive) = self.panels[panel].location.clone() else { return; };
        let other = 1 - panel;
        let Some(destination) = self.panels[other].current_dir_owned() else {
            return self.notify("Drugi panel musi wskazywać lokalny folder");
        };
        let members = match self.current_targets(panel) {
            Ok(members) => members,
            Err(reason) => return self.notify(reason),
        };
        if !self.unlock_panel_items(panel, &members) {
            return;
        }
        let source_archive = archive.archive_path.clone();
        let lines = vec![
            format!("Archiwum {}{}", source_archive.display(), archive_internal_display_path(&archive.inside_path)),
            "Wpisy zostaną usunięte z archiwum po sprawdzeniu plików w miejscu docelowym.".to_owned(),
        ];
        let title = transfer_confirmation(true, &members, &destination.display().to_string());
        if !show_transfer_prompt(self.hwnd, &title, lines, Some(&self.nvda)) {
            self.notify("anulowano");
            return;
        }

        let display_destination = destination.clone();
        let job = Job { archive, members, destination };
        let (result_sender, results) = mpsc::channel();
        let outcome = run_progress_dialog(self.hwnd, "Przenoszenie z archiwum",
            vec![format!("Przenoszenie do {}", display_destination.display())], Some(&self.nvda),
            ProgressDialogOptions::file_transfer(),
            move |window, sender, canceled, conflicts| {
                let mut progress = ProgressReporter::new(sender, window, canceled, "przenoszenie z archiwum",
                    ItemCounts::default(), conflicts);
                let mut result = MoveResult::default();
                let operation = job.execute(&mut progress, &mut result);
                let (message, speech, outcome) = match operation {
                    Ok(()) => (result.summary(), String::new(), WorkerOutcome::Success),
                    Err(error) if is_canceled_io_error(&error) => (
                        format!("Anulowano przenoszenie. {}", result.summary()),
                        String::new(),
                        WorkerOutcome::Canceled,
                    ),
                    Err(error) => {
                        let message = format!("Nie ukończono przenoszenia. {error}. {}", result.summary());
                        (message.clone(), message.clone(), WorkerOutcome::Error(message))
                    }
                };
                let _ = result_sender.send(result);
                progress.finish(&message, speech, outcome);
            },
        );
        let mut result = results.try_recv().unwrap_or_default();
        if !result.moved.is_empty() {
            self.file_undo.record(file_undo::Kind::ArchiveMove, std::mem::take(&mut result.undo), result.moved.len() + 1);
            let source = &mut self.panels[panel];
            source.marked.retain(|path| !result.moved.contains(path));
            let preferred = source.preferred_path_after_removal(&result.moved);
            if let Err(error) = self.refresh_panel_after_mutation(panel, preferred) {
                self.report_error(error);
            }
        } else if result.saved != 0 {
            self.file_undo.record(file_undo::Kind::Copy, std::mem::take(&mut result.undo), result.saved);
        }
        if result.saved != 0 && self.panels[other].current_dir() == Some(display_destination.as_path()) {
            let preferred = result.first_saved.as_deref().and_then(Path::file_name)
                .map(|name| display_destination.join(name));
            if let Err(error) = self.refresh_panel_after_mutation(other, preferred) {
                self.report_error(error);
            }
        }
        match outcome {
            Ok(WorkerOutcome::Success) if result.skipped > 0 => self.notify_result(result.summary()),
            Ok(WorkerOutcome::Canceled) if result.saved > 0 => self.notify_result(format!("Anulowano. {}", result.summary())),
            Ok(WorkerOutcome::Canceled) => self.notify("anulowano"),
            Err(error) => self.report_error(error),
            _ => {}
        }
    }
}

impl MoveResult {
    fn summary(&self) -> String {
        if self.saved > self.moved.len() {
            format!("Zapisano {}. Wpisy źródłowe pozostały w archiwum.", pluralized_elements(self.saved))
        } else if self.skipped > 0 {
            format!("Przeniesiono {}. Pominięto {}.", pluralized_elements(self.moved.len()), pluralized_elements(self.skipped))
        } else if self.moved.is_empty() {
            "Archiwum pozostało bez zmian.".to_owned()
        } else {
            "Przenoszenie ukończone.".to_owned()
        }
    }
}

impl Job {
    fn execute(self, progress: &mut ProgressReporter, result: &mut MoveResult) -> io::Result<()> {
        let canceled = progress.cancel_flag.clone();
        if !archive_can_be_updated(&self.archive) {
            return Err(io::Error::other("Archiwum źródłowe jest tylko do odczytu"));
        }
        let archive = archive_write_path(&self.archive.archive_path)?;
        let _source_read = open_for_verification(&archive, FILE_SHARE_READ | FILE_SHARE_DELETE)?;
        let source_version = CopySnapshot::read_path(&archive, &canceled)?;
        let original = read_manifest(&archive, &canceled)?;
        let destination = fs::canonicalize(&self.destination)?;
        let members: Vec<_> = self.members.iter().map(|path| normalize_archive_inner_path(path)).collect();
        let expected = expected_extraction(&original, &self.archive.inside_path, &members)?;
        validate_destinations(&archive, &destination, &members)?;
        let representative = members.first().and_then(|member| member.file_name()).unwrap();
        let undo_parent = file_undo::CopyStep::capture_parent(&destination.join(representative))
            .filter(|_| recycle_bin::available(&[self.destination.join(representative)]));
        progress.total = expected.values().fold(ItemCounts::default(), |mut counts, entry| {
            match entry {
                Extracted::Directory => counts.directories += 1,
                Extracted::File(size) => {
                    counts.files += 1;
                    counts.bytes = counts.bytes.saturating_add(*size);
                }
            }
            counts
        });

        let mut published = Vec::new();
        let mut digests = FileDigests::new();
        let extracted = transfer_io::with_archive_extraction_stage(&destination, |payload, stage| {
            let args = checked_extraction_args(&archive, &members, payload, stage)?;
            run_7z_checked_with_progress(args.iter().map(|arg| arg.as_os_str()), progress,
                "Wypakowywanie do folderu roboczego.", Some(&archive), Some(&destination),
                ItemCounts::default(), progress.total)?;
            digests = verify_extracted_tree(payload, expected, &canceled)?;
            for member in members {
                check_summary_canceled(&canceled)?;
                validate_destinations(&archive, &destination, std::slice::from_ref(&member))?;
                let target = destination.join(member.file_name().unwrap());
                let (operation, saved) = unsafe {
                    transfer_io::stage_local_item_with_mode(&target, progress,
                        LocalCopyMode::VerifyPublication { undoable: undo_parent.is_some() },
                        |staged, _| {
                            transfer_io::rename_new(&payload.join(&member), staged)?;
                            Ok(OperationResult::Done)
                        })
                }?;
                match operation {
                    OperationResult::Done => {
                        result.saved += 1;
                        let saved = saved.ok_or_else(|| io::Error::other("Nie można potwierdzić zapisanej kopii"))?;
                        result.first_saved.get_or_insert_with(|| saved.path.clone());
                        published.push((member, saved));
                    }
                    OperationResult::Skipped => result.skipped += 1,
                    OperationResult::Canceled => return Err(io::ErrorKind::Interrupted.into()),
                }
            }
            Ok(())
        });
        let outcome = extracted.and_then(|()| {
            if published.is_empty() { return Ok(None); }
            check_summary_canceled(&canceled)?;
            progress.update("Sprawdzanie zapisanych plików i przygotowanie archiwum.", Some(&archive), Some(&destination));
            commit_moved_members(&archive, &source_version, &original, &published, &digests, &canceled, undo_parent.is_some())
        });
        if outcome.is_ok() {
            result.moved = published.iter().map(|(member, _)| member.clone()).collect();
        }
        if let Some(parent) = undo_parent
            && let Some(entries) = published.into_iter().map(|(member, publication)| {
                let expected = member_digests(&member, &digests);
                file_undo::CopyStep::published_archive(publication, &self.destination, parent.clone(), expected)
            }).collect::<Option<Vec<_>>>()
        {
            result.undo = entries;
        }
        if let Some(rewind) = outcome?
            && result.undo.len() == result.moved.len()
        {
            result.undo.push(file_undo::UndoStep::Archive(Box::new(rewind)));
        }
        Ok(())
    }
}

pub(super) fn has_relative_name(raw_path: &str) -> bool {
    let name = raw_path.trim_end_matches(['/', '\\']);
    !name.is_empty() && name.split(['/', '\\']).all(|part| {
        !matches!(part, "" | "." | "..")
            && matches!(Path::new(part).components().next(), Some(std::path::Component::Normal(_)))
    })
}

fn can_write_member_path(raw_path: &str) -> bool {
    raw_path.trim_end_matches(['/', '\\']).split(['/', '\\'])
        .all(|name| file_apps::validate_filename(name).is_ok())
}

pub(super) fn is_regular_member(raw_path: &str, values: &HashMap<String, String>) -> bool {
    let link = ["Symbolic Link", "Hard Link", "Link", "Reparse"]
        .iter().any(|key| values.get(*key).is_some_and(|value| !value.trim().is_empty()));
    let extra_stream = values.get("Alternate Stream").is_some_and(|value| value.trim() == "+");
    let linked = values.get("Links").and_then(|value| value.trim().parse::<u64>().ok())
        .is_some_and(|count| count > 1);
    let special_mode = values.get("Mode").or_else(|| values.get("Attributes"))
        .and_then(|value| value.split_ascii_whitespace().last())
        .is_some_and(|mode| mode.len() >= 10 && mode.starts_with(['l', 'b', 'c', 'p', 's']));
    can_write_member_path(raw_path) && !link && !extra_stream && !linked && !special_mode
}

pub(super) fn read_manifest(path: &Path, cancel: &AtomicBool) -> io::Result<BTreeMap<PathBuf, ArchiveListItem>> {
    let mut result = BTreeMap::new();
    for member in parse_archive_list_with_cancel(path, Some(cancel))? {
        if result.insert(member.path.clone(), member).is_some() {
            return Err(io::Error::other("Archiwum zawiera powtarzające się ścieżki"));
        }
    }
    Ok(result)
}

fn expected_extraction(
    original: &BTreeMap<PathBuf, ArchiveListItem>, inside: &Path, members: &[PathBuf],
) -> io::Result<BTreeMap<PathBuf, Extracted>> {
    let inside = normalize_archive_inner_path(inside);
    let selected: HashSet<&Path> = members.iter().map(PathBuf::as_path).collect();
    if members.is_empty() || selected.len() != members.len() || members.iter().any(|member| {
        member.parent() != Some(inside.as_path()) || !can_write_member_path(&archive_inner_to_7z_arg(member))
    }) {
        return Err(io::Error::other("Wybierz pozycje z bieżącego folderu archiwum"));
    }
    if original.values().any(|member| !member.has_relative_name) {
        return Err(io::Error::other("Archiwum zawiera niejednoznaczne ścieżki"));
    }
    let mut expected = BTreeMap::new();
    for (path, member) in original {
        if !path.ancestors().any(|ancestor| selected.contains(ancestor)) { continue; }
        if !member.safe_local_member {
            return Err(io::Error::other("Wybrane wpisy zawierają dowiązania, dodatkowe strumienie lub nazwy niedozwolone w Windows"));
        }
        let item = if member.is_dir {
            Extracted::Directory
        } else {
            Extracted::File(member.size.ok_or_else(|| io::Error::other("7-Zip nie podał rozmiaru wybranego pliku"))?)
        };
        expected.insert(path.clone(), item);
    }
    let mut parents = HashSet::new();
    for path in expected.keys() {
        parents.extend(path.ancestors().skip(1).take_while(|parent| !parent.as_os_str().is_empty()).map(Path::to_path_buf));
    }
    for parent in parents {
        if original.get(&parent).is_some_and(|entry| !entry.is_dir || !entry.safe_local_member) {
            return Err(io::Error::other("Ścieżka wybranej pozycji obejmuje wpis, który nie jest zwykłym folderem"));
        }
        if *expected.entry(parent).or_insert(Extracted::Directory) != Extracted::Directory {
            return Err(io::Error::other("Ta sama ścieżka w archiwum oznacza plik i folder"));
        }
    }
    if !members.iter().all(|member| expected.contains_key(member)) {
        return Err(io::Error::other("Wybranej pozycji nie ma już w archiwum. Odśwież panel."));
    }
    let mut windows_names = HashSet::new();
    if !expected.keys().all(|path| windows_names.insert(archive_inner_to_7z_arg(path).to_lowercase())) {
        return Err(io::Error::other("Wybrane nazwy po wypakowaniu kolidują w Windows"));
    }
    Ok(expected)
}

fn validate_destinations(archive: &Path, destination: &Path, members: &[PathBuf]) -> io::Result<()> {
    let canonical_archive = fs::canonicalize(archive)?;
    let archive_state = LocalPathState::read(archive)?;
    let archive_parents: HashSet<_> = canonical_archive.ancestors().map(|path| path.to_string_lossy().to_lowercase()).collect();
    for member in members {
        let target = destination.join(member.file_name().unwrap());
        let physical_target = match fs::canonicalize(&target) {
            Ok(path) => path,
            Err(error) if error.kind() == io::ErrorKind::NotFound => target,
            Err(error) => return Err(error),
        };
        if archive_parents.contains(&physical_target.to_string_lossy().to_lowercase())
            || LocalPathState::read(&physical_target).is_ok_and(|state| state.same_object(&archive_state))
        {
            return Err(io::Error::other("Miejsce docelowe obejmuje archiwum źródłowe"));
        }
    }
    Ok(())
}

pub(super) fn verify_extracted_tree(root: &Path, mut expected: BTreeMap<PathBuf, Extracted>, cancel: &AtomicBool) -> io::Result<FileDigests> {
    let mut digests = BTreeMap::new();
    let mut folders = vec![PathBuf::new()];
    while let Some(folder) = folders.pop() {
        check_summary_canceled(cancel)?;
        for entry in fs::read_dir(root.join(&folder))? {
            check_summary_canceled(cancel)?;
            let entry = entry?;
            let path = normalize_archive_inner_path(&folder.join(entry.file_name()));
            let metadata = fs::symlink_metadata(entry.path())?;
            let item = if metadata.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 {
                return Err(io::Error::other("Wypakowany wpis jest dowiązaniem"));
            } else if metadata.is_dir() {
                folders.push(path.clone());
                Extracted::Directory
            } else {
                Extracted::File(metadata.len())
            };
            if expected.remove(&path) != Some(item) {
                return Err(io::Error::other("Wypakowana zawartość różni się od listy wpisów archiwum"));
            }
            if matches!(item, Extracted::File(_)) {
                let mut file = open_for_verification(&entry.path(), FILE_SHARE_READ)?;
                digests.insert(path, file_digest(&mut file, cancel)?);
            }
        }
    }
    if !expected.is_empty() {
        return Err(io::Error::other("Brakuje części wybranych wpisów po wypakowaniu"));
    }
    Ok(digests)
}

pub(super) fn open_for_verification(path: &Path, share: u32) -> io::Result<fs::File> {
    let file = fs::OpenOptions::new().read(true).share_mode(share)
        .custom_flags(FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_REPARSE_POINT).open(path)?;
    if file.metadata()?.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 {
        return Err(io::Error::other("Pozycja do sprawdzenia jest dowiązaniem"));
    }
    Ok(file)
}

pub(super) fn file_digest(file: &mut fs::File, cancel: &AtomicBool) -> io::Result<[u8; 32]> {
    let mut buffer = vec![0; 128 * 1024];
    let mut digest = Sha256::new();
    loop {
        check_summary_canceled(cancel)?;
        let count = file.read(&mut buffer)?;
        if count == 0 { return Ok(digest.finalize().into()); }
        digest.update(&buffer[..count]);
    }
}

struct ArchiveVersion {
    state: LocalPathState,
    attributes: u32,
    digest: [u8; 32],
    streams: Vec<(ntfs_streams::NamedStream, [u8; 32])>,
}

impl ArchiveVersion {
    fn lock(path: &Path, cancel: &AtomicBool) -> io::Result<(Self, Vec<fs::File>)> {
        let share = FILE_SHARE_READ | FILE_SHARE_DELETE;
        let mut file = open_for_verification(path, share)?;
        let state = LocalPathState::read_handle(&file)?;
        let attributes = file.metadata()?.file_attributes();
        let inventory = ntfs_streams::inventory(&file)?;
        let digest = file_digest(&mut file, cancel)?;
        let mut handles = vec![file];
        let mut streams = Vec::new();
        for stream in inventory {
            let mut file = open_for_verification(&stream.path(path), share)?;
            let hash = file_digest(&mut file, cancel)?;
            handles.push(file);
            streams.push((stream, hash));
        }
        Ok((Self { state, attributes, digest, streams }, handles))
    }

    fn verify(&self, path: &Path, cancel: &AtomicBool, message: &'static str) -> io::Result<(LocalPathState, Vec<fs::File>)> {
        let (actual, handles) = Self::lock(path, cancel)?;
        if self.state.same_renamed_version(&actual.state) && self.attributes == actual.attributes
            && self.digest == actual.digest && self.streams == actual.streams
        {
            Ok((actual.state, handles))
        } else {
            Err(io::Error::other(message))
        }
    }
}

pub(super) struct ArchiveRewind {
    pub(super) path: PathBuf,
    pub(super) first_member: PathBuf,
    pub(super) rename: Option<(PathBuf, PathBuf)>,
    pub(super) created_folder: Option<PathBuf>,
    backup: transfer_io::ArchiveBackup,
    before: ArchiveVersion,
    after: ArchiveVersion,
}

pub(super) struct PreparedArchiveRewind {
    current: LocalPathState,
    saved: LocalPathState,
    handles: (Vec<fs::File>, Vec<fs::File>),
}

impl ArchiveRewind {
    pub(super) fn prepare_restore(&self, cancel: &AtomicBool) -> io::Result<PreparedArchiveRewind> {
        let (current, updated) = self.after.verify(&self.path, cancel, "Archiwum zostało zmienione po operacji")?;
        let (saved, backup) = self.before.verify(&self.backup.path(), cancel, "Zapisana poprzednia wersja archiwum została zmieniona")?;
        Ok(PreparedArchiveRewind { current, saved, handles: (updated, backup) })
    }

    pub(super) fn restore_prepared(&self, prepared: PreparedArchiveRewind, cancel: &AtomicBool) -> io::Result<OperationResult> {
        check_summary_canceled(cancel)?;
        let displaced = self.backup.restore(&self.path, &prepared.current, &prepared.saved)?;
        drop(prepared.handles);
        drop(displaced);
        Ok(OperationResult::Done)
    }

    pub(super) fn restore(&self, cancel: &AtomicBool) -> io::Result<OperationResult> {
        self.restore_prepared(self.prepare_restore(cancel)?, cancel)
    }
}

fn write_selection<'a>(path: &Path, members: impl IntoIterator<Item = &'a Path>) -> io::Result<()> {
    let mut contents = String::new();
    for member in members {
        contents.push_str(&archive_inner_to_7z_arg(member));
        contents.push('\n');
    }
    fs::write(path, contents)
}

fn checked_extraction_args(
    archive: &Path, members: &[PathBuf], output: &Path, work: &Path,
) -> io::Result<Vec<OsStringLike>> {
    let selection = work.join("selection.txt");
    write_selection(&selection, members.iter().map(PathBuf::as_path))?;
    Ok(vec![
        OsStringLike::from("x"), OsStringLike::from("-bsp1"),
        OsStringLike::from("-y"), OsStringLike::from("-ssc"), OsStringLike::from("-spd"),
        OsStringLike::from("-scsUTF-8"), OsStringLike::from(format!("-i@{}", selection.display())),
        OsStringLike::from(format!("-o{}", output.display())), OsStringLike::from("--"),
        OsStringLike::from_path(archive),
    ])
}

pub(super) fn verify_packed_sources(
    archive: &Path, roots: &[PathBuf], expected: BTreeMap<PathBuf, Extracted>,
    digests: &FileDigests, cancel: &AtomicBool,
) -> io::Result<()> {
    let manifest = read_manifest(archive, cancel)?;
    if manifest.values().any(|entry| !entry.has_relative_name) {
        return Err(io::Error::other("Zapisane wpisy różnią się od wybranych źródeł"));
    }
    let mut output_tree = BTreeMap::new();
    for (path, entry) in manifest.iter().filter(|(path, _)| roots.iter().any(|root| path.starts_with(root))) {
        if !entry.safe_local_member {
            return Err(io::Error::other("Weryfikacja obejmuje wpis niedostępny w folderze Windows"));
        }
        let item = if entry.is_dir { Extracted::Directory } else {
            Extracted::File(entry.size.ok_or_else(|| io::Error::other("7-Zip nie podał rozmiaru wpisu"))?)
        };
        output_tree.insert(path.clone(), item);
    }
    let parents: HashSet<_> = output_tree.keys().flat_map(|path| path.ancestors().skip(1)
        .take_while(|parent| !parent.as_os_str().is_empty()).map(Path::to_path_buf)).collect();
    for parent in parents {
        if manifest.get(&parent).is_some_and(|entry| !entry.safe_local_member || !entry.is_dir)
            || *output_tree.entry(parent).or_insert(Extracted::Directory) != Extracted::Directory
        {
            return Err(io::Error::other("Ścieżka wpisu przebiega przez pozycję inną niż zwykły folder"));
        }
    }
    let mut windows_names = HashSet::new();
    if expected.iter().any(|(path, item)| output_tree.get(path) != Some(item))
        || !output_tree.keys().all(|path| windows_names.insert(archive_inner_to_7z_arg(path).to_lowercase()))
    {
        return Err(io::Error::other("Zapisane wpisy różnią się od wybranych źródeł"));
    }
    let work = archive.parent().unwrap();
    let output = work.join("verification");
    fs::create_dir(&output)?;
    let mut command = seven_zip_command()?;
    command.args(checked_extraction_args(archive, roots, &output, work)?.iter().map(|arg| arg.as_os_str()));
    checked_7z_output(run_cancelable_7z(&mut command, cancel, None, |_| {})?)?;
    let actual = verify_extracted_tree(&output, output_tree, cancel)?;
    if digests.iter().any(|(path, expected)| actual.get(path) != Some(expected)) {
        return Err(io::Error::other("Zapisane w archiwum dane różnią się od plików źródłowych"));
    }
    Ok(())
}

fn commit_moved_members(
    archive: &Path, source_version: &CopySnapshot, original: &BTreeMap<PathBuf, ArchiveListItem>,
    published: &[(PathBuf, LocalPublication)], digests: &FileDigests, cancel: &AtomicBool, keep_backup: bool,
) -> io::Result<Option<ArchiveRewind>> {
    let mut destination_handles = Vec::new();
    let members: Vec<_> = published.iter().map(|(path, _)| path.clone()).collect();
    let updated = |output: &Path| -> io::Result<()> {
        source_version.verify(archive, cancel)?;
        let source_file = fs::File::open(archive)?;
        let streams = ntfs_streams::Snapshot::capture(&source_file)?;
        remove_members(archive, output, original, &members, cancel)?;
        streams.copy_to(archive, &source_file, output, Some(cancel))?;
        source_version.verify(archive, cancel)?;
        Ok(())
    };
    if !keep_backup {
        stage_archive_update(archive, cancel, |source, output| {
            source.ok_or_else(|| io::Error::other("Archiwum źródłowe było przeniesione lub usunięte"))?;
            updated(output)?;
            destination_handles = verify_publications(published, digests, cancel)?;
            Ok(())
        })?;
        return Ok(None);
    }

    update_archive_with_backup(archive, published[0].0.clone(), cancel, |output| {
        // The helper preserves the archive's Windows streams during publication.
        source_version.verify(archive, cancel)?;
        remove_members(archive, output, original, &members, cancel)?;
        source_version.verify(archive, cancel)?;
        destination_handles = verify_publications(published, digests, cancel)?;
        Ok(())
    }).map(Some)
}

pub(super) fn update_archive_with_backup(
    archive: &Path, first_member: PathBuf, cancel: &AtomicBool, write: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<ArchiveRewind> {
    let (before, source_handles) = ArchiveVersion::lock(archive, cancel)?;
    let extension = archive.extension().ok_or_else(|| io::Error::other("Nie można określić formatu archiwum"))?;
    let mut verified_after = None;
    let mut archive_handles = Vec::new();
    let backup = transfer_io::stage_undoable_archive(archive, &before.state, |payload| {
        let output = payload.with_extension(extension);
        let _password = archive_password::share(archive, &output);
        let source_file = &source_handles[0];
        let streams = ntfs_streams::Snapshot::capture(source_file)?;
        write(&output)?;
        streams.copy_to(archive, source_file, &output, Some(cancel))?;
        let (version, handles) = ArchiveVersion::lock(&output, cancel)?;
        verified_after = Some(version);
        archive_handles = handles;
        transfer_io::rename_new(&output, payload)?;
        check_summary_canceled(cancel)
    })?;
    Ok(ArchiveRewind {
        path: archive.to_path_buf(),
        first_member,
        rename: None,
        created_folder: None,
        backup, before, after: verified_after.unwrap(),
    })
}

pub(super) fn remove_members(
    source: &Path, output: &Path, original: &BTreeMap<PathBuf, ArchiveListItem>,
    members: &[PathBuf], cancel: &AtomicBool,
) -> io::Result<()> {
    let selection = output.with_file_name("remove-selection.txt");
    write_selection(&selection, members.iter().map(PathBuf::as_path))?;
    let mut command = seven_zip_command()?;
    command.args(["d", "-y", "-ssc", "-spd", "-scsUTF-8", "-u-"])
        .arg(format!("-i@{}", selection.display())).arg(format!("-u!{}", output.display()))
        .arg("--").arg(source);
    checked_7z_output(run_cancelable_7z(&mut command, cancel, None, |_| {})?)?;
    let mut actual = read_manifest(output, cancel)?;
    let moved: HashSet<&Path> = members.iter().map(PathBuf::as_path).collect();
    for (path, entry) in original {
        check_summary_canceled(cancel)?;
        if path.ancestors().any(|ancestor| moved.contains(ancestor)) { continue; }
        if !actual.remove(path).is_some_and(|remaining| same_item(entry, &remaining)) {
            return Err(io::Error::other("Kopia archiwum nie zachowała pozostałych wpisów"));
        }
    }
    if !actual.is_empty() {
        return Err(io::Error::other("Kopia archiwum nadal zawiera wpisy przeznaczone do przeniesienia"));
    }
    Ok(())
}

pub(super) fn same_item(before: &ArchiveListItem, after: &ArchiveListItem) -> bool {
    before.is_dir == after.is_dir && before.size == after.size && before.checksum == after.checksum
}

fn verify_publications(
    published: &[(PathBuf, LocalPublication)], digests: &FileDigests, cancel: &AtomicBool,
) -> io::Result<Vec<fs::File>> {
    let mut handles = Vec::new();
    for (member, destination) in published {
        check_summary_canceled(cancel)?;
        let mut root = open_for_verification(&destination.path, FILE_SHARE_READ)?;
        let expected = destination.copy.as_ref().ok_or_else(|| io::Error::other("Nie można sprawdzić zapisanej kopii"))?;
        expected.verify(&destination.path, cancel)?;
        for (path, digest) in digests.range(member.clone()..).take_while(|(path, _)| path.starts_with(member)) {
            let relative = path.strip_prefix(member).unwrap();
            let matches = if relative.as_os_str().is_empty() {
                file_digest(&mut root, cancel)? == *digest
            } else {
                let mut file = open_for_verification(&destination.path.join(relative), FILE_SHARE_READ)?;
                let matches = file_digest(&mut file, cancel)? == *digest;
                handles.push(file);
                matches
            };
            if !matches {
                return Err(io::Error::other(format!("Zawartość zapisanej kopii zmieniła się: {}", destination.path.display())));
            }
        }
        handles.push(root);
    }
    Ok(handles)
}

fn member_digests(member: &Path, digests: &FileDigests) -> FileDigests {
    digests.range(member.to_path_buf()..).take_while(|(path, _)| path.starts_with(member))
        .map(|(path, digest)| (path.strip_prefix(member).unwrap().to_path_buf(), *digest)).collect()
}

pub(super) fn verify_saved_digests(root: &Path, digests: &FileDigests, cancel: &AtomicBool) -> io::Result<()> {
    for (relative, expected) in digests {
        let path = if relative.as_os_str().is_empty() { root.to_path_buf() } else { root.join(relative) };
        let mut file = open_for_verification(&path, FILE_SHARE_READ | FILE_SHARE_DELETE)?;
        if file_digest(&mut file, cancel)? != *expected {
            return Err(io::Error::other(format!("Zawartość zapisanej kopii „{}” została zmieniona", display_name(&path))));
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn reporter(choice: Option<ConflictChoice>) -> ProgressReporter {
        let (events, _) = mpsc::channel();
        let (responses, conflicts) = mpsc::channel();
        if let Some(choice) = choice { responses.send(choice).unwrap(); }
        ProgressReporter::new(events, null_mut(), Arc::new(AtomicBool::new(false)), "próba przeniesienia",
            ItemCounts::default(), conflicts)
    }

    #[test]
    #[ignore = "wymaga 7-Zip, test zapisywalnego archiwum i lokalnego NTFS"]
    fn archive_move_publishes_files_and_folders_before_removing_only_their_members() {
        let root = unique_temp_file_path("AmigaFmTests", "archive-move").unwrap();
        let input = root.join("Próbki");
        let parent = Path::new("Rozdział");
        fs::create_dir_all(input.join(parent).join("Folder Żółć")).unwrap();
        fs::write(input.join(parent).join("Folder Żółć").join("Plik.txt"), b"folder data").unwrap();
        fs::write(input.join(parent).join("Przenieś.txt"), b"moved file").unwrap();
        fs::write(input.join(parent).join("Zachowaj.txt"), b"keep in archive").unwrap();
        for extension in ["zip", "7z", "tar", "wim"] {
            let archive_path = root.join(format!("Źródło.{extension}"));
            let destination = root.join(format!("Wynik {extension}"));
            fs::create_dir(&destination).unwrap();
            let mut progress = reporter(None);
            add_files_to_archive(&ArchiveLocation::root(archive_path.clone()), &[input.join(parent)], &input,
                &progress.cancel_flag).unwrap();
            let stream = format!("{}:AmigaFM-test", archive_path.display());
            fs::write(&stream, b"archive metadata").unwrap();
            let mut result = MoveResult::default();
            Job {
                archive: ArchiveLocation { archive_path: archive_path.clone(), inside_path: parent.to_path_buf() },
                members: vec![parent.join("Folder Żółć"), parent.join("Przenieś.txt")], destination: destination.clone(),
            }.execute(&mut progress, &mut result).unwrap();
            assert_eq!(result.moved.len(), 2, "{extension}");
            assert_eq!(fs::read(destination.join("Folder Żółć").join("Plik.txt")).unwrap(), b"folder data");
            assert_eq!(fs::read(destination.join("Przenieś.txt")).unwrap(), b"moved file");
            assert!(!destination.join(parent).exists());
            let after = read_manifest(&archive_path, &progress.cancel_flag).unwrap();
            assert!(after.contains_key(&parent.join("Zachowaj.txt")));
            assert!(!after.contains_key(&parent.join("Przenieś.txt")));
            assert!(!after.contains_key(&parent.join("Folder Żółć")));
            assert_eq!(read_7z_item_prefix(&archive_path, &parent.join("Zachowaj.txt"), Some(15), 128,
                &progress.cancel_flag).unwrap(), b"keep in archive");
            assert_eq!(fs::read(&stream).unwrap(), b"archive metadata");
            let mut result = MoveResult::default();
            Job { archive: ArchiveLocation::root(archive_path.clone()), members: vec![parent.to_path_buf()],
                destination: destination.clone() }.execute(&mut reporter(None), &mut result).unwrap();
            assert_eq!(result.moved.len(), 1);
            assert!(read_manifest(&archive_path, &AtomicBool::new(false)).unwrap().is_empty(), "{extension}");
        }
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    #[ignore = "wymaga 7-Zip, rzeczywiste pliki testowe"]
    fn archive_move_keeps_skipped_entries_and_checks_both_ends_before_removing_source() {
        let root = unique_temp_file_path("AmigaFmTests", "archive-move-safety").unwrap();
        fs::create_dir(&root).unwrap();
        let target = root.join("Cel");
        fs::create_dir(&target).unwrap();
        let archive = root.join("Źródło.zip");
        let mut writer = zip::ZipWriter::new(fs::File::create(&archive).unwrap());
        for (path, data) in [
            ("Poziom/Pominięty.txt", b"archive skip".as_slice()),
            ("Poziom/Folder/Przenieś.txt", b"implicit folder".as_slice()),
        ] {
            writer.start_file(path, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(data).unwrap();
        }
        writer.finish().unwrap();
        fs::write(target.join("Pominięty.txt"), b"existing local").unwrap();
        let parent = PathBuf::from("Poziom");
        let mut progress = reporter(Some(ConflictChoice::Skip));
        let mut result = MoveResult::default();
        Job {
            archive: ArchiveLocation { archive_path: archive.clone(), inside_path: parent.clone() },
            members: vec![parent.join("Pominięty.txt"), parent.join("Folder")], destination: target.clone(),
        }.execute(&mut progress, &mut result).unwrap();
        assert_eq!((result.saved, result.skipped, result.moved.len()), (1, 1, 1));
        assert_eq!(fs::read(target.join("Pominięty.txt")).unwrap(), b"existing local");
        assert_eq!(fs::read(target.join("Folder").join("Przenieś.txt")).unwrap(), b"implicit folder");
        assert!(validate_destinations(&archive, &fs::canonicalize(&root).unwrap(),
            &[PathBuf::from("Źródło.zip")]).is_err());
        let cancel = AtomicBool::new(false);
        let original = read_manifest(&archive, &cancel).unwrap();
        let source_version = CopySnapshot::read_path(&archive, &cancel).unwrap();
        let bytes = fs::read(&archive).unwrap();
        let destination = target.join("Sprawdzana kopia.txt");
        fs::write(&destination, b"archive skip").unwrap();
        let publication = LocalPublication {
            path: destination.clone(),
            state: LocalPathState::read(&destination).unwrap(),
            copy: Some(CopySnapshot::read_path(&destination, &cancel).unwrap()),
            previous: None,
        };
        fs::write(&destination, b"changed copy").unwrap();
        let member = parent.join("Pominięty.txt");
        let digests = BTreeMap::from([(member.clone(), Sha256::digest(b"archive skip").into())]);
        let published = [(member, publication)];
        assert!(commit_moved_members(&archive, &source_version, &original, &published, &digests, &cancel, true).is_err());
        assert_eq!(fs::read(&archive).unwrap(), bytes);
        assert_eq!(fs::read(&destination).unwrap(), b"changed copy");
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    #[ignore = "wymaga 7-Zip, rzeczywiste pliki testowe"]
    fn archive_move_undo_restores_exact_versions_in_order_and_rejects_changed_streams() {
        let root = unique_temp_file_path("AmigaFmTests", "archive-move-undo").unwrap();
        fs::create_dir(&root).unwrap();
        let archive = root.join("Źródło.zip");
        let stream = PathBuf::from(format!("{}:AmigaFM-test", archive.display()));
        let mut writer = zip::ZipWriter::new(fs::File::create(&archive).unwrap());
        for (member, contents) in [("A.txt", b"first".as_slice()), ("B.txt", b"second".as_slice())] {
            writer.start_file(member, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(contents).unwrap();
        }
        writer.finish().unwrap();
        fs::write(&stream, b"saved note").unwrap();
        let original = fs::read(&archive).unwrap();
        let cancel = AtomicBool::new(false);
        let remove = |name, contents: &[u8]| {
            let member = PathBuf::from(name);
            let target = root.join("Cel").join(&member);
            fs::write(&target, contents).unwrap();
            let publication = LocalPublication {
                state: LocalPathState::read(&target).unwrap(),
                copy: Some(CopySnapshot::read_path(&target, &cancel).unwrap()),
                path: target, previous: None,
            };
            let expected = CopySnapshot::read_path(&archive, &cancel).unwrap();
            let manifest = read_manifest(&archive, &cancel).unwrap();
            let digests = FileDigests::from([(member.clone(), Sha256::digest(contents).into())]);
            commit_moved_members(&archive, &expected, &manifest, &[(member, publication)], &digests,
                &cancel, true).unwrap().unwrap()
        };
        fs::create_dir(root.join("Cel")).unwrap();
        let first = remove("A.txt", b"first");
        let intermediate = fs::read(&archive).unwrap();
        let second = remove("B.txt", b"second");
        let last = fs::read(&archive).unwrap();
        assert!(first.restore(&cancel).is_err());
        assert_eq!(fs::read(&archive).unwrap(), last);
        let time = fs::metadata(&archive).unwrap().modified().unwrap();
        fs::write(&stream, b"other note").unwrap();
        fs::OpenOptions::new().write(true).open(&archive).unwrap()
            .set_times(fs::FileTimes::new().set_modified(time)).unwrap();
        let error = second.restore(&cancel).err().unwrap();
        assert!(error.to_string().contains("Archiwum zostało zmienione"), "{error}");
        assert_eq!(fs::read(&stream).unwrap(), b"other note");
        fs::write(&stream, b"saved note").unwrap();
        fs::OpenOptions::new().write(true).open(&archive).unwrap()
            .set_times(fs::FileTimes::new().set_modified(time)).unwrap();
        cancel.store(true, Ordering::Release);
        assert_eq!(second.restore(&cancel).err().unwrap().kind(), io::ErrorKind::Interrupted);
        cancel.store(false, Ordering::Release);
        assert!(matches!(second.restore(&cancel), Ok(OperationResult::Done)));
        assert_eq!(fs::read(&archive).unwrap(), intermediate);
        assert!(matches!(first.restore(&cancel), Ok(OperationResult::Done)));
        assert_eq!(fs::read(&archive).unwrap(), original);
        assert_eq!(fs::read(&stream).unwrap(), b"saved note");
        let first_backup = first.backup.path().parent().unwrap().to_path_buf();
        let second_backup = second.backup.path().parent().unwrap().to_path_buf();
        drop((first, second));
        assert!(!first_backup.exists() && !second_backup.exists());
        fs::remove_dir_all(root).unwrap();
    }
}

use std::collections::{BTreeMap, BTreeSet};
use std::path::Component;

use windows_sys::Win32::Storage::FileSystem::FILE_SHARE_READ;

use super::archive_move::{self, Extracted, FileDigests};
use super::file_undo::UndoStep;
use super::transfer_io::{self, CopySnapshot, HeldArchiveSource};
use super::*;

struct Plan<'a> {
    destination: PathBuf,
    inside: &'a Path,
    source: &'a Path,
    roots: Vec<Root<'a>>,
}

struct Root<'a> {
    relative: &'a Path,
    // The place under the open archive folder, different when both versions are kept.
    member: PathBuf,
}

impl<'a> Plan<'a> {
    fn new(archive: &'a ArchiveLocation, paths: &'a [PathBuf], source: &'a Path) -> io::Result<Self> {
        let destination = archive_write_path(&archive.archive_path)?;
        let resolved = match fs::canonicalize(&destination) {
            Ok(path) => path,
            Err(error) if error.kind() == io::ErrorKind::NotFound => {
                let (Some(parent), Some(name)) = (destination.parent(), destination.file_name()) else {
                    return Err(error);
                };
                fs::canonicalize(parent)?.join(name)
            }
            Err(error) => return Err(error),
        };
        let archive_identity = transfer_io::LocalPathState::read(&resolved).ok();
        let mut relative = BTreeSet::new();
        for path in paths {
            let physical = fs::canonicalize(path)?;
            if resolved.starts_with(&physical) || archive_identity.as_ref().is_some_and(|archive| {
                transfer_io::LocalPathState::read(&physical).is_ok_and(|input| archive.same_object(&input))
            }) {
                return Err(io::Error::other("Archiwum docelowe znajduje się w wybranym źródle"));
            }
            let path = path.strip_prefix(source)
                .map_err(|_| io::Error::other("Wybrana pozycja znajduje się poza folderem źródłowym"))?;
            if path.as_os_str().is_empty() {
                return Err(io::Error::other("Wybierz pozycję wewnątrz folderu źródłowego"));
            }
            validate_relative(path)?;
            relative.insert(path);
        }
        if relative.is_empty() {
            return Err(io::Error::other("Brak elementów do dodania"));
        }
        let roots = relative.iter().copied().filter(|path| {
            !path.ancestors().skip(1).any(|parent| relative.contains(parent))
        }).map(|relative| Root { relative, member: relative.to_path_buf() }).collect();
        validate_relative(&archive.inside_path)?;
        Ok(Self { destination, inside: &archive.inside_path, source, roots })
    }

    fn write(&self, original: Option<&Path>, output: &Path, cancel: &AtomicBool) -> io::Result<()> {
        if self.inside.as_os_str().is_empty() && self.roots.iter()
            .all(|root| root.relative.components().count() == 1 && root.member == root.relative)
        {
            let inputs: Vec<_> = self.roots.iter().map(|root| root.relative).collect();
            return archive_add_from_directory(original, output, self.source, &inputs, cancel);
        }
        let directory = output.with_file_name("input");
        fs::create_dir(&directory)?;
        let mut top_folders = BTreeSet::new();
        for root in &self.roots {
            let member = self.inside.join(&root.member);
            let staged = directory.join(&member);
            fs::create_dir_all(staged.parent().unwrap())?;
            copy_local_item(&self.source.join(root.relative), &staged, Some(cancel), &mut None)?;
            top_folders.insert(PathBuf::from(member.iter().next().unwrap()));
        }
        let inputs: Vec<_> = top_folders.iter().map(PathBuf::as_path).collect();
        archive_add_from_directory(original, output, &directory, &inputs, cancel)
    }

    fn proof(&self, cancel: &AtomicBool) -> io::Result<Vec<Input>> {
        self.roots.iter().map(|root| {
            check_summary_canceled(cancel)?;
            let path = self.source.join(root.relative);
            let before = CopySnapshot::read_path(&path, cancel)?;
            let contents = SourceContents::read(&path, cancel)?;
            before.verify(&path, cancel)?;
            Ok(Input { path, member: normalize_archive_inner_path(&self.inside.join(&root.member)), before, contents })
        }).collect()
    }
}

/// Names already used in the archive. 7-Zip replaces files whose names differ only in case.
struct Contents<'a> {
    files: HashMap<String, &'a ArchiveListItem>,
    folders: HashSet<String>,
}

#[derive(Default)]
struct Overlap<'a> {
    files: Vec<(PathBuf, &'a ArchiveListItem)>,
    // A file under the name of a folder, or the other way round.
    mixed: bool,
}

fn member_key(path: &Path) -> String {
    archive_inner_to_7z_arg(path).to_lowercase()
}

impl<'a> Contents<'a> {
    fn new(items: &'a [ArchiveListItem]) -> Self {
        let mut contents = Self { files: HashMap::new(), folders: HashSet::new() };
        for item in items {
            if item.is_dir {
                contents.folders.insert(member_key(&item.path));
            } else {
                contents.files.insert(member_key(&item.path), item);
            }
            contents.folders.extend(item.path.ancestors().skip(1).map(member_key));
        }
        contents
    }

    fn has(&self, path: &Path) -> bool {
        let key = member_key(path);
        self.files.contains_key(&key) || self.folders.contains(&key)
    }

    fn overlap(&self, source: &Path, member: &Path, cancel: &AtomicBool) -> io::Result<Overlap<'a>> {
        let mut overlap = Overlap {
            mixed: member.ancestors().skip(1).any(|folder| self.files.contains_key(&member_key(folder))),
            ..Default::default()
        };
        let mut pending = vec![(source.to_path_buf(), member.to_path_buf())];
        while let Some((path, member)) = pending.pop() {
            check_summary_canceled(cancel)?;
            if !self.has(&member) {
                continue;
            }
            let file = self.files.get(&member_key(&member));
            if fs::symlink_metadata(&path)?.is_dir() {
                overlap.mixed |= file.is_some();
                for entry in fs::read_dir(&path)? {
                    let entry = entry?;
                    pending.push((entry.path(), member.join(entry.file_name())));
                }
            } else if let Some(item) = file {
                overlap.files.push((path, *item));
            } else {
                overlap.mixed = true;
            }
        }
        overlap.files.sort_by(|a, b| a.0.cmp(&b.0));
        Ok(overlap)
    }

    /// Asks about every selected item that would replace something in the archive.
    fn resolve(
        &self, plan: &mut Plan<'_>, shown: &Path, outcome: &mut Outcome, cancel: &AtomicBool,
        ask: &mut dyn FnMut(&Path, ConflictBackup, Vec<String>) -> io::Result<ConflictChoice>,
    ) -> io::Result<()> {
        let mut taken: HashSet<String> = plan.roots.iter().map(|root| member_key(&plan.inside.join(&root.member))).collect();
        for mut root in std::mem::take(&mut plan.roots) {
            let source = plan.source.join(root.relative);
            let member = plan.inside.join(&root.member);
            let overlap = self.overlap(&source, &member, cancel)?;
            if overlap.mixed || !overlap.files.is_empty() {
                let backup = if overlap.mixed { ConflictBackup::ArchiveMixed } else { ConflictBackup::Archive };
                match ask(&shown.join(&member), backup, overlap.details(&source))? {
                    // The window does not offer it, and it must not cost the other answers.
                    ConflictChoice::Replace if overlap.mixed => {
                        outcome.skipped += 1;
                        outcome.blocked.push(display_name(&source));
                        continue;
                    }
                    ConflictChoice::Replace | ConflictChoice::Merge => {}
                    ConflictChoice::KeepBoth => {
                        root.member = self.free_name(plan.inside, &root.member, source.is_dir(), &taken)?;
                        taken.insert(member_key(&plan.inside.join(&root.member)));
                        outcome.renamed.push(root.member.clone());
                    }
                    ConflictChoice::Skip => {
                        outcome.skipped += 1;
                        continue;
                    }
                    ConflictChoice::Cancel => return Err(io::ErrorKind::Interrupted.into()),
                }
            }
            plan.roots.push(root);
        }
        Ok(())
    }

    fn free_name(&self, inside: &Path, member: &Path, folder: bool, taken: &HashSet<String>) -> io::Result<PathBuf> {
        let (base, extension) = if folder { (member.file_name(), None) } else { (member.file_stem(), member.extension()) };
        for number in 2..=u32::MAX {
            let name = transfer_io::filename_with_suffix(base.unwrap_or_default(), &format!(" ({number})"), extension)?;
            let candidate = member.with_file_name(name);
            let full = inside.join(&candidate);
            if !self.has(&full) && !taken.contains(&member_key(&full)) {
                return Ok(candidate);
            }
        }
        Err(io::Error::other("Nie znaleziono wolnej nazwy dla kopii"))
    }
}

impl Overlap<'_> {
    fn details(&self, source: &Path) -> Vec<String> {
        let mut lines = Vec::new();
        if self.mixed {
            lines.push("W archiwum pod tą nazwą jest folder zamiast pliku albo plik zamiast folderu. Nie można go zastąpić.".to_owned());
            return lines;
        }
        let compared: Vec<_> = self.files.iter().map(|(path, item)| {
            let info = fs::symlink_metadata(path).ok();
            let date = info.as_ref().and_then(|info| info.modified().ok());
            let archived = item.modified_label.as_deref().and_then(archive_time);
            (info.map(|info| info.len()), date, item.size, archived, newer(date, archived))
        }).collect();
        if let [(size, date, archived_size, archived_date, newer)] = compared.as_slice()
            && self.files[0].0 == source
        {
            match newer {
                Some(std::cmp::Ordering::Less) => lines.push("Nowszy jest plik w archiwum.".to_owned()),
                Some(std::cmp::Ordering::Greater) => lines.push("Nowszy jest plik źródłowy.".to_owned()),
                Some(std::cmp::Ordering::Equal) => lines.push("Oba pliki mają tę samą datę.".to_owned()),
                None => {}
            }
            match size.zip(*archived_size).map(|(source, archived)| source.cmp(&archived)) {
                Some(std::cmp::Ordering::Less) => lines.push("Większy jest plik w archiwum.".to_owned()),
                Some(std::cmp::Ordering::Greater) => lines.push("Większy jest plik źródłowy.".to_owned()),
                Some(std::cmp::Ordering::Equal) => lines.push("Oba pliki mają ten sam rozmiar.".to_owned()),
                None => {}
            }
            for (title, size, date) in [("Źródło", size, date), ("W archiwum", archived_size, archived_date)] {
                let size = size.map(|size| format!(", {}", format_bytes(size).replace('.', ","))).unwrap_or_default();
                let date = date.and_then(format_system_time_label).map(|date| format!(", {date}")).unwrap_or_default();
                lines.push(format!("{title}{size}{date}"));
            }
        } else {
            let names: Vec<_> = self.files.iter().take(3).map(|(path, _)| display_name(path)).collect();
            let more = if self.files.len() > names.len() { " i inne" } else { "" };
            lines.push(format!("Pliki z tego folderu, które są już w archiwum: {}. {}{more}.", self.files.len(), names.join(", ")));
            let older = compared.iter().filter(|(.., newer)| *newer == Some(std::cmp::Ordering::Less)).count();
            if older > 0 {
                lines.push(format!("Nowsze w archiwum: {older}."));
            }
            lines.push("Zastąp podmieni te pliki. Pozostałe pliki w archiwum zostaną.".to_owned());
        }
        lines.push("Po zastąpieniu Ctrl+Z może przywrócić poprzednie archiwum do zamknięcia programu.".to_owned());
        lines
    }
}

// ZIP stores times with a precision of two seconds.
fn newer(source: Option<SystemTime>, archived: Option<SystemTime>) -> Option<std::cmp::Ordering> {
    let (source, archived) = source.zip(archived)?;
    let difference = source.duration_since(archived).unwrap_or_else(|error| error.duration());
    Some(if difference <= Duration::from_secs(2) { std::cmp::Ordering::Equal } else { source.cmp(&archived) })
}

// 7-Zip lists local time as 2026-12-28 15:32:41.7220060.
fn archive_time(label: &str) -> Option<SystemTime> {
    use windows_sys::Win32::Storage::FileSystem::LocalFileTimeToFileTime;
    use windows_sys::Win32::System::Time::SystemTimeToFileTime;

    let numbers = label.get(..19)?.split(['-', ' ', ':']).map(|part| part.parse().ok()).collect::<Option<Vec<u16>>>()?;
    let [year, month, day, hour, minute, second] = numbers[..] else { return None; };
    let time = SYSTEMTIME {
        wYear: year, wMonth: month, wDayOfWeek: 0, wDay: day,
        wHour: hour, wMinute: minute, wSecond: second, wMilliseconds: 0,
    };
    let mut local = FILETIME { dwLowDateTime: 0, dwHighDateTime: 0 };
    let mut utc = local;
    if unsafe { SystemTimeToFileTime(&time, &mut local) == 0 || LocalFileTimeToFileTime(&local, &mut utc) == 0 } {
        return None;
    }
    let ticks = u64::from(utc.dwHighDateTime) << 32 | u64::from(utc.dwLowDateTime);
    Some(UNIX_EPOCH + Duration::from_secs((ticks / 10_000_000).checked_sub(11_644_473_600)?))
}

fn validate_relative(path: &Path) -> io::Result<()> {
    for component in path.components() {
        let Component::Normal(name) = component else {
            return Err(io::Error::other("Nieprawidłowa ścieżka wpisu w archiwum"));
        };
        file_apps::validate_filename(&name.to_string_lossy()).map_err(io::Error::other)?;
    }
    Ok(())
}

#[derive(PartialEq, Eq)]
struct SourceContents {
    items: BTreeMap<PathBuf, Extracted>,
    digests: FileDigests,
    streams: BTreeMap<PathBuf, Vec<(ntfs_streams::NamedStream, [u8; 32])>>,
}

impl SourceContents {
    fn read(path: &Path, cancel: &AtomicBool) -> io::Result<Self> {
        let mut data = Self { items: BTreeMap::new(), digests: BTreeMap::new(), streams: BTreeMap::new() };
        let mut pending = vec![(path.to_path_buf(), PathBuf::new())];
        while let Some((path, relative)) = pending.pop() {
            check_summary_canceled(cancel)?;
            let mut file = archive_move::open_for_verification(&path, FILE_SHARE_READ)?;
            let metadata = file.metadata()?;
            if metadata.is_dir() {
                data.items.insert(relative.clone(), Extracted::Directory);
                for entry in fs::read_dir(&path)? {
                    let entry = entry?;
                    let name = entry.file_name();
                    file_apps::validate_filename(&name.to_string_lossy()).map_err(io::Error::other)?;
                    pending.push((entry.path(), relative.join(name)));
                }
            } else {
                data.items.insert(relative.clone(), Extracted::File(metadata.len()));
                data.digests.insert(relative.clone(), archive_move::file_digest(&mut file, cancel)?);
            }
            let streams = ntfs_streams::inventory(&file)?.into_iter().map(|stream| {
                let mut file = archive_move::open_for_verification(&stream.path(&path), FILE_SHARE_READ)?;
                let digest = archive_move::file_digest(&mut file, cancel)?;
                Ok((stream, digest))
            }).collect::<io::Result<Vec<_>>>()?;
            if !streams.is_empty() {
                data.streams.insert(relative, streams);
            }
        }
        Ok(data)
    }

    fn verify(&self, path: &Path, cancel: &AtomicBool) -> io::Result<()> {
        if Self::read(path, cancel)? == *self {
            Ok(())
        } else {
            Err(io::Error::other("Zawartość źródła zmieniła się od czasu pakowania"))
        }
    }
}

struct Input {
    path: PathBuf,
    member: PathBuf,
    before: CopySnapshot,
    contents: SourceContents,
}

pub(super) struct SourceUndo {
    pub(super) source: HeldArchiveSource,
    contents: SourceContents,
}

impl SourceUndo {
    pub(super) fn validate(&self, cancel: &AtomicBool) -> io::Result<()> {
        self.source.validate(cancel)?;
        self.contents.verify(&self.source.saved_path(), cancel)
    }

    pub(super) fn restore(&self, cancel: &AtomicBool) -> io::Result<OperationResult> {
        self.validate(cancel)?;
        check_summary_canceled(cancel)?;
        self.source.restore()?;
        Ok(OperationResult::Done)
    }
}

#[derive(Default)]
pub(super) struct Outcome {
    pub(super) history: Vec<UndoStep>,
    pub(super) kept: Vec<String>,
    pub(super) moved: HashSet<PathBuf>,
    pub(super) added: usize,
    pub(super) skipped: usize,
    // Skipped although the user chose to replace them.
    pub(super) blocked: Vec<String>,
    pub(super) renamed: Vec<PathBuf>,
}

impl Outcome {
    pub(super) fn summary(&self, move_mode: bool) -> String {
        let count = if move_mode { self.moved.len() } else { self.added };
        let mut text = match (self.added, move_mode) {
            (0, _) => "Archiwum pozostało bez zmian".to_owned(),
            (_, true) => format!("Przeniesiono do archiwum. {}", pluralized_elements(count)),
            (_, false) => format!("Dodano do archiwum. {}", pluralized_elements(count)),
        };
        if self.skipped > 0 {
            text.push_str(&format!(". Pominięto {}", pluralized_elements(self.skipped)));
        }
        if !self.blocked.is_empty() {
            text.push_str(&format!(
                ". Nie można zastąpić folderu plikiem ani pliku folderem: {}", self.blocked.join(", "),
            ));
        }
        text
    }
}

pub(super) fn add_to_existing(
    archive: &ArchiveLocation, targets: &[PathBuf], source: &Path, move_mode: bool, cancel: &AtomicBool,
    ask: &mut dyn FnMut(&Path, ConflictBackup, Vec<String>) -> io::Result<ConflictChoice>,
) -> io::Result<Outcome> {
    if !archive_can_be_updated(archive) {
        return Err(io::Error::other("Archiwum docelowe jest tylko do odczytu"));
    }
    let mut plan = Plan::new(archive, targets, source)?;
    let listed = transfer_io::LocalPathState::read(&plan.destination)?;
    let items = parse_archive_list_with_cancel(&plan.destination, Some(cancel))?;
    let mut outcome = Outcome::default();
    let contents = Contents::new(&items);
    contents.resolve(&mut plan, &archive.archive_path, &mut outcome, cancel, ask)?;
    if plan.roots.is_empty() {
        return Ok(outcome);
    }
    outcome.added = plan.roots.len();
    let sources = if move_mode { plan.proof(cancel)? } else { Vec::new() };
    let first = normalize_archive_inner_path(&plan.inside.join(&plan.roots[0].member));
    let rewind = archive_move::update_archive_with_backup(&plan.destination, first, cancel, |output| {
        // The archive is locked now, so the answers still apply to what it contains.
        if transfer_io::LocalPathState::read(&plan.destination)? != listed {
            return Err(io::Error::other("Archiwum zmieniło się po sprawdzeniu nazw. Spróbuj ponownie"));
        }
        plan.write(Some(&plan.destination), output, cancel)?;
        if move_mode {
            verify_sources(output, &sources, cancel)?;
        }
        Ok(())
    })?;
    outcome.history.push(UndoStep::Archive(Box::new(rewind)));
    for input in sources {
        let held = transfer_io::hold_archive_source(&input.path, &input.before, cancel, |path| input.contents.verify(path, cancel));
        match held {
            Ok(source) => {
                outcome.moved.insert(input.path);
                outcome.history.push(UndoStep::ArchiveSource(Box::new(SourceUndo { source, contents: input.contents })));
            }
            Err(error) if is_canceled_io_error(&error) => {
                outcome.kept.push(format!("{} – pozostał po anulowaniu", display_name(&input.path)));
            }
            Err(error) => outcome.kept.push(format!("{} – {error}", display_name(&input.path))),
        }
    }
    Ok(outcome)
}

fn verify_sources(archive: &Path, inputs: &[Input], cancel: &AtomicBool) -> io::Result<()> {
    let mut roots = Vec::new();
    let mut nodes = BTreeMap::new();
    let mut digests = FileDigests::new();
    for input in inputs {
        let path = |relative: &Path| if relative.as_os_str().is_empty() {
            input.member.clone()
        } else {
            input.member.join(relative)
        };
        roots.push(input.member.clone());
        nodes.extend(input.contents.items.iter().map(|(relative, item)| (path(relative), *item)));
        digests.extend(input.contents.digests.iter().map(|(relative, digest)| (path(relative), *digest)));
    }
    archive_move::verify_packed_sources(archive, &roots, nodes, &digests, cancel)
}

#[cfg(test)]
pub(super) fn add_without_history(
    archive: &ArchiveLocation, targets: &[PathBuf], source: &Path, cancel: &AtomicBool,
) -> io::Result<()> {
    let plan = Plan::new(archive, targets, source)?;
    stage_archive_update(&plan.destination, cancel, |original, output| plan.write(original, output, cancel))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    #[ignore = "wymaga 7z.exe w PATH, uruchamiany osobno z kompilacją kandydata"]
    fn archive_incoming_undo_restores_both_sides_in_all_update_formats() {
        let root = unique_temp_file_path("AmigaFmTests", "archive-incoming-undo").unwrap();
        let source = root.join("Źródło");
        let seed_folder = source.join("Rozdział");
        let moved = source.join("Żółć");
        fs::create_dir_all(&seed_folder).unwrap();
        fs::create_dir_all(moved.join("Pusty")).unwrap();
        fs::write(seed_folder.join("Zachowaj.txt"), b"keep in archive").unwrap();
        let copied = source.join("Kopia.txt");
        fs::write(&copied, b"copy into archive").unwrap();
        let moved_file = moved.join("Przenieś.txt");
        fs::write(&moved_file, b"move into archive").unwrap();
        let streams = PathBuf::from(format!("{}:AmigaFM-test", copied.display()));
        fs::write(&streams, b"source metadata").unwrap();
        let cancel = AtomicBool::new(false);
        for extension in ["zip", "7z", "tar", "wim"] {
            let path = root.join(format!("Próba.{extension}"));
            add_without_history(&ArchiveLocation::root(path.clone()), std::slice::from_ref(&seed_folder),
                &source, &cancel).unwrap();
            let archive = ArchiveLocation { archive_path: path.clone(), inside_path: PathBuf::from("Rozdział") };
            let archive_stream = PathBuf::from(format!("{}:AmigaFM-test", path.display()));
            fs::write(&archive_stream, b"archive metadata").unwrap();
            let before = fs::read(&path).unwrap();

            let mut unasked = |_: &Path, _, _| -> io::Result<ConflictChoice> { panic!("no name is taken") };
            let copied_group = add_to_existing(&archive, std::slice::from_ref(&copied), &source, false, &cancel, &mut unasked).unwrap();
            assert!(copied_group.kept.is_empty());
            assert!(matches!(copied_group.history.as_slice(), [UndoStep::Archive(_)]));
            let after_copy = fs::read(&path).unwrap();
            assert_eq!(fs::read(&streams).unwrap(), b"source metadata");
            let moved_group = add_to_existing(&archive, std::slice::from_ref(&moved), &source, true, &cancel, &mut unasked)
                .unwrap_or_else(|error| panic!("{extension}: {error}"));
            assert!(moved_group.kept.is_empty(), "{}: {:?}", extension, moved_group.kept);
            let [UndoStep::Archive(rewind), UndoStep::ArchiveSource(held)] = moved_group.history.as_slice() else {
                panic!("{extension}: expected both sides in undo history");
            };
            assert!(!moved.exists());
            let member = Path::new("Rozdział").join("Żółć").join("Przenieś.txt");
            assert_eq!(read_7z_item_prefix(&path, &member, Some(17), 248, &cancel).unwrap(), b"move into archive");
            let after_move = fs::read(&path).unwrap();
            fs::write(&moved, b"unrelated occupant").unwrap();
            assert_eq!(held.validate(&cancel).unwrap_err().kind(), io::ErrorKind::AlreadyExists);
            assert_eq!(fs::read(&path).unwrap(), after_move);
            fs::rename(&moved, root.join(format!("Zachowana pozycja.{extension}"))).unwrap();
            let prepared = rewind.prepare_restore(&cancel).unwrap();
            assert!(matches!(held.restore(&cancel), Ok(OperationResult::Done)));
            assert!(matches!(rewind.restore_prepared(prepared, &cancel), Ok(OperationResult::Done)));
            assert_eq!(fs::read(&path).unwrap(), after_copy);
            let [UndoStep::Archive(original)] = copied_group.history.as_slice() else { unreachable!() };
            assert!(matches!(original.restore(&cancel), Ok(OperationResult::Done)));
            assert_eq!(fs::read(&path).unwrap(), before);
            assert_eq!(fs::read(&archive_stream).unwrap(), b"archive metadata");
            assert_eq!(fs::read(&moved_file).unwrap(), b"move into archive");
            assert!(moved.join("Pusty").is_dir());
        }
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn dates_in_archives_are_compared_with_their_precision() {
        let time = archive_time("2026-07-01 12:30:40").unwrap();
        assert!(format_system_time_label(time).unwrap().ends_with("12:30"));
        assert_eq!(archive_time("2026-07-01 12:30:42.7220060").unwrap(), time + Duration::from_secs(2));
        assert!(archive_time("").is_none() && archive_time("2026-13-01 12:30:40").is_none());
        let at = |seconds| newer(Some(time + Duration::from_secs(seconds)), Some(time + Duration::from_secs(10)));
        assert_eq!([at(11), at(7), at(13)].map(Option::unwrap),
            [std::cmp::Ordering::Equal, std::cmp::Ordering::Less, std::cmp::Ordering::Greater]);
        assert!(newer(Some(time), None).is_none());
    }

    #[test]
    #[ignore = "wymaga 7z.exe w PATH, uruchamiany osobno z kompilacją kandydata"]
    fn taken_names_in_an_archive_are_asked_about_before_anything_is_replaced() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("Źródło");
        fs::create_dir_all(source.join("Zdjęcia")).unwrap();
        let (plan, photos, new) = (source.join("Plan.txt"), source.join("Zdjęcia"), source.join("nowy.txt"));
        fs::write(&plan, b"newer in the archive").unwrap();
        fs::write(photos.join("a.jpg"), b"archived photo").unwrap();
        fs::write(photos.join("b.jpg"), b"only in the archive").unwrap();
        let cancel = AtomicBool::new(false);
        let path = dir.path().join("Próba.zip");
        let archive = ArchiveLocation { archive_path: path.clone(), inside_path: PathBuf::from("Rok") };
        add_without_history(&archive, &[plan.clone(), photos.clone()], &source, &cancel).unwrap();

        // The source gets an older, longer file under a name that differs only in case.
        fs::remove_file(&plan).unwrap();
        let plan = source.join("PLAN.txt");
        fs::write(&plan, b"older, but longer than the archived one").unwrap();
        fs::File::options().write(true).open(&plan).unwrap()
            .set_modified(SystemTime::now() - Duration::from_secs(86_400)).unwrap();
        fs::remove_file(photos.join("b.jpg")).unwrap();
        fs::write(photos.join("a.jpg"), b"other photo").unwrap();
        fs::write(&new, b"new").unwrap();
        let targets = [new.clone(), plan.clone(), photos.clone()];
        let before = fs::read(&path).unwrap();
        let read = |member: &str| read_7z_item_prefix(&path, Path::new(member), None, 100, &cancel).unwrap();

        // Giving up changes nothing.
        let refused = add_to_existing(&archive, &targets, &source, true, &cancel, &mut |_, _, _| Ok(ConflictChoice::Cancel));
        assert!(is_canceled_io_error(&refused.err().unwrap()));
        assert_eq!(fs::read(&path).unwrap(), before);

        // Skipped sources stay, also when moving, and the rest is added.
        let mut asked = Vec::new();
        let result = add_to_existing(&archive, &targets, &source, true, &cancel, &mut |target, _, details| {
            asked.push((display_name(target), details.join(" ")));
            Ok(ConflictChoice::Skip)
        }).unwrap();
        assert_eq!((result.added, result.skipped, result.moved.len()), (1, 2, 1));
        assert_eq!(result.summary(true), "Przeniesiono do archiwum. 1 element. Pominięto 2 elementy");
        assert!(!new.exists() && plan.exists() && photos.join("a.jpg").exists());
        assert!(asked[0].0 == "PLAN.txt" && asked[0].1.contains("Nowszy jest plik w archiwum. Większy jest plik źródłowy."), "{asked:?}");
        assert!(asked[1].0 == "Zdjęcia" && asked[1].1.contains("są już w archiwum: 1. a.jpg."), "{asked:?}");
        assert_eq!(read("Rok/Plan.txt"), b"newer in the archive");

        // Keeping both versions uses a free name; replacing a folder keeps its other files.
        let result = add_to_existing(&archive, &[plan.clone(), photos.clone()], &source, false, &cancel, &mut |target, _, _| {
            Ok(if target.ends_with("PLAN.txt") { ConflictChoice::KeepBoth } else { ConflictChoice::Replace })
        }).unwrap();
        assert_eq!(result.renamed, [PathBuf::from("PLAN (2).txt")]);
        assert_eq!(result.summary(false), "Dodano do archiwum. 2 elementy");
        assert_eq!(read("Rok/Plan.txt"), b"newer in the archive");
        assert_eq!(read("Rok/PLAN (2).txt"), b"older, but longer than the archived one");
        assert_eq!(read("Rok/Zdjęcia/a.jpg"), b"other photo");
        assert_eq!(read("Rok/Zdjęcia/b.jpg"), b"only in the archive");

        // A file cannot replace a folder.
        fs::remove_dir_all(&photos).unwrap();
        fs::write(&photos, b"file").unwrap();
        let before = fs::read(&path).unwrap();
        let mut kinds = Vec::new();
        let mut replace = |_: &Path, backup, _| {
            kinds.push(backup);
            Ok(ConflictChoice::Replace)
        };
        let result = add_to_existing(&archive, &[photos.clone()], &source, false, &cancel, &mut replace).unwrap();
        assert_eq!(result.summary(false),
            "Archiwum pozostało bez zmian. Pominięto 1 element. Nie można zastąpić folderu plikiem ani pliku folderem: Zdjęcia");
        assert_eq!(fs::read(&path).unwrap(), before);
        // The rest is still replaced, and a skipped source stays also when moving.
        let result = add_to_existing(&archive, &[plan.clone(), photos.clone()], &source, true, &cancel, &mut replace).unwrap();
        assert_eq!((result.added, result.skipped, result.moved.len()), (1, 1, 1));
        assert!(photos.exists() && !plan.exists());
        assert!(kinds == [ConflictBackup::ArchiveMixed, ConflictBackup::Archive, ConflictBackup::ArchiveMixed]);
        assert_eq!(read("Rok/PLAN.txt"), b"older, but longer than the archived one");
        assert_eq!(read("Rok/Zdjęcia/a.jpg"), b"other photo");
        let result = add_to_existing(&archive, &[photos], &source, false, &cancel, &mut |_, _, _| Ok(ConflictChoice::Skip)).unwrap();
        assert!(result.history.is_empty());
        assert_eq!(result.summary(false), "Archiwum pozostało bez zmian. Pominięto 1 element");
    }

    #[test]
    #[ignore = "wymaga 7z.exe w PATH, uruchamiany osobno z kompilacją kandydata"]
    fn archive_incoming_checks_saved_bytes_before_vacating_a_source() {
        let root = unique_temp_file_path("AmigaFmTests", "archive-incoming-verify").unwrap();
        let source = root.join("Źródło");
        fs::create_dir_all(&source).unwrap();
        let path = source.join("Próba.txt");
        fs::write(&path, b"original").unwrap();
        let archive = root.join("Próba.zip");
        let cancel = AtomicBool::new(false);
        let plan_archive = ArchiveLocation::root(archive.clone());
        add_without_history(&plan_archive, std::slice::from_ref(&path), &source, &cancel).unwrap();
        fs::write(&path, b"modified").unwrap();
        let plan = Plan::new(&plan_archive, std::slice::from_ref(&path), &source).unwrap();
        let proof = plan.proof(&cancel).unwrap();
        let before = fs::read(&archive).unwrap();
        let error = verify_sources(&archive, &proof, &cancel).unwrap_err();
        assert!(error.to_string().contains("dane różnią się"), "{error}");
        assert_eq!(fs::read(&archive).unwrap(), before);
        assert_eq!(fs::read(&path).unwrap(), b"modified");
        fs::remove_dir_all(&root).unwrap();
    }
}

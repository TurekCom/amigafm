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
    roots: Vec<&'a Path>,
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
        }).collect();
        validate_relative(&archive.inside_path)?;
        Ok(Self { destination, inside: &archive.inside_path, source, roots })
    }

    fn write(&self, original: Option<&Path>, output: &Path, cancel: &AtomicBool) -> io::Result<()> {
        if self.inside.as_os_str().is_empty() && self.roots.iter().all(|relative| relative.components().count() == 1) {
            return archive_add_from_directory(original, output, self.source, &self.roots, cancel);
        }
        let directory = output.with_file_name("input");
        fs::create_dir(&directory)?;
        let mut top_folders = BTreeSet::new();
        for relative in &self.roots {
            let member = self.inside.join(relative);
            let staged = directory.join(&member);
            fs::create_dir_all(staged.parent().unwrap())?;
            copy_local_item(&self.source.join(relative), &staged, Some(cancel), &mut None)?;
            top_folders.insert(PathBuf::from(member.iter().next().unwrap()));
        }
        let inputs: Vec<_> = top_folders.iter().map(PathBuf::as_path).collect();
        archive_add_from_directory(original, output, &directory, &inputs, cancel)
    }

    fn proof(&self, cancel: &AtomicBool) -> io::Result<Vec<Input>> {
        self.roots.iter().map(|relative| {
            check_summary_canceled(cancel)?;
            let path = self.source.join(relative);
            let before = CopySnapshot::read_path(&path, cancel)?;
            let contents = SourceContents::read(&path, cancel)?;
            before.verify(&path, cancel)?;
            Ok(Input { path, member: normalize_archive_inner_path(&self.inside.join(relative)), before, contents })
        }).collect()
    }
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
}

pub(super) fn add_to_existing(
    archive: &ArchiveLocation, targets: &[PathBuf], source: &Path, move_mode: bool, cancel: &AtomicBool,
) -> io::Result<Outcome> {
    if !archive_can_be_updated(archive) {
        return Err(io::Error::other("Archiwum docelowe jest tylko do odczytu"));
    }
    let plan = Plan::new(archive, targets, source)?;
    let sources = if move_mode { plan.proof(cancel)? } else { Vec::new() };
    let first = normalize_archive_inner_path(&plan.inside.join(plan.roots[0]));
    let rewind = archive_move::update_archive_with_backup(&plan.destination, first, cancel, |output| {
        plan.write(Some(&plan.destination), output, cancel)?;
        if move_mode {
            verify_sources(output, &sources, cancel)?;
        }
        Ok(())
    })?;
    let mut outcome = Outcome { history: vec![UndoStep::Archive(Box::new(rewind))], ..Outcome::default() };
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

            let copied_group = add_to_existing(&archive, std::slice::from_ref(&copied), &source, false, &cancel).unwrap();
            assert!(copied_group.kept.is_empty());
            assert!(matches!(copied_group.history.as_slice(), [UndoStep::Archive(_)]));
            let after_copy = fs::read(&path).unwrap();
            assert_eq!(fs::read(&streams).unwrap(), b"source metadata");
            let moved_group = add_to_existing(&archive, std::slice::from_ref(&moved), &source, true, &cancel)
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

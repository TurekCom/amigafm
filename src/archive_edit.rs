use std::collections::BTreeMap;

use super::archive_move::{ArchiveRewind, read_manifest, remove_members, same_item, update_archive_with_backup};
use super::file_undo::{Kind, UndoStep};
use super::*;

fn checked_manifest(path: &Path, cancel: &AtomicBool) -> io::Result<BTreeMap<PathBuf, ArchiveListItem>> {
    let entries = read_manifest(path, cancel)?;
    if entries.values().any(|entry| !entry.has_relative_name) {
        return Err(io::Error::other("Archiwum zawiera niejednoznaczne ścieżki"));
    }
    Ok(entries)
}

fn check_members(
    archive: &ArchiveLocation, entries: &BTreeMap<PathBuf, ArchiveListItem>, members: &[PathBuf],
) -> io::Result<()> {
    let inside = normalize_archive_inner_path(&archive.inside_path);
    if members.is_empty() || members.iter().any(|item| item.parent() != Some(inside.as_path())
        || !archive_move::has_relative_name(&archive_inner_to_7z_arg(item))) {
        return Err(io::Error::other("Wybierz pozycje z bieżącego folderu archiwum"));
    }
    if members.iter().any(|item| !entries.keys().any(|entry| entry.starts_with(item))) {
        return Err(io::Error::other("Pozycja zniknęła z archiwum. Odśwież panel i spróbuj ponownie."));
    }
    Ok(())
}

fn ensure_vacant<'a>(paths: impl Iterator<Item = &'a PathBuf>, member: &Path) -> io::Result<()> {
    let prefix = archive_inner_to_7z_arg(member).to_lowercase();
    for path in paths {
        let name = archive_inner_to_7z_arg(path).to_lowercase();
        if name == prefix || name.strip_prefix(&prefix).is_some_and(|tail| tail.starts_with('/')) {
            return Err(io::Error::new(io::ErrorKind::AlreadyExists, "W archiwum jest już plik lub folder o tej nazwie"));
        }
    }
    Ok(())
}

fn verify_members(
    mut after: BTreeMap<PathBuf, ArchiveListItem>, expected: impl IntoIterator<Item = (PathBuf, ArchiveListItem)>,
    changed_member: &Path, cancel: &AtomicBool,
) -> io::Result<()> {
    for (path, entry) in expected {
        check_summary_canceled(cancel)?;
        if !after.remove(&path).is_some_and(|actual| same_item(&entry, &actual)) {
            return Err(io::Error::other("7-Zip nie zachował wszystkich oczekiwanych wpisów"));
        }
    }
    // Updating an implied folder can add explicit entries for its ancestors.
    if after.iter().any(|(path, entry)| !entry.is_dir || path == changed_member || !changed_member.starts_with(path)) {
        return Err(io::Error::other("7-Zip zapisał dodatkowe wpisy poza zmienianą pozycją"));
    }
    Ok(())
}

pub(super) fn create_archive_folder(archive: &ArchiveLocation, name: &str, cancel: &AtomicBool) -> io::Result<ArchiveRewind> {
    file_apps::validate_filename(name).map_err(io::Error::other)?;
    let destination = editable_path(archive)?;
    let parent = normalize_archive_inner_path(&archive.inside_path);
    let member = parent.join(name);
    let mut undo = update_archive_with_backup(&destination, member.clone(), cancel, |output| {
        let original = checked_manifest(&destination, cancel)?;
        if !parent.as_os_str().is_empty()
            && (original.get(&parent).is_some_and(|entry| !entry.is_dir)
                || !original.keys().any(|entry| entry.starts_with(&parent)))
        {
            return Err(io::Error::other("Bieżący folder w archiwum nie jest już dostępny. Odśwież panel."));
        }
        ensure_vacant(original.keys(), &member)?;
        let input = output.with_file_name("input");
        fs::create_dir_all(input.join(&member))?;
        let mut command = archive_add_command(Some(&destination), output, &input, &["-ssc", "-spd"])?;
        command.arg(&member);
        checked_7z_output(run_cancelable_7z(&mut command, cancel, None, |_| {})?)?;
        let mut after = checked_manifest(output, cancel)?;
        if !after.remove(&member).is_some_and(|entry| entry.is_dir) {
            return Err(io::Error::other("7-Zip nie zapisał folderu pod oczekiwaną ścieżką"));
        }
        verify_members(after, original, &member, cancel)
    })?;
    undo.created_folder = Some(member);
    Ok(undo)
}

fn accepted_name(name: Option<String>, reason: &str) -> Result<Option<String>, Rejected> {
    match name {
        Some(name) if file_apps::validate_filename(name.trim()).is_err() => Err(Rejected::new(name, reason)),
        name => Ok(name.map(|name| name.trim().to_owned())),
    }
}

pub(super) fn rename_archive_member(
    archive: &ArchiveLocation, source: &Path, name: &str, cancel: &AtomicBool,
) -> io::Result<ArchiveRewind> {
    file_apps::validate_filename(name).map_err(io::Error::other)?;
    let destination = editable_path(archive)?;
    let source = normalize_archive_inner_path(source);
    let renamed = source.with_file_name(name);
    let mut undo = update_archive_with_backup(&destination, source.clone(), cancel, |output| {
        let original = checked_manifest(&destination, cancel)?;
        check_members(archive, &original, std::slice::from_ref(&source))?;
        ensure_vacant(original.keys().filter(|path| !path.starts_with(&source)), &renamed)?;
        let mut command = seven_zip_command()?;
        command.args(["rn", "-y", "-ssc", "-spd", "-u-"])
            .arg(format!("-u!{}", output.display()))
            .arg("--").arg(&destination)
            .arg(archive_inner_to_7z_arg(&source))
            .arg(archive_inner_to_7z_arg(&renamed));
        checked_7z_output(run_cancelable_7z(&mut command, cancel, None, |_| {})?)?;
        let expected = original.into_iter()
            .map(|(path, entry)| (relocated_member(&path, &source, &renamed).unwrap_or(path), entry));
        verify_members(checked_manifest(output, cancel)?, expected, &renamed, cancel)
    })?;
    undo.rename = Some((source, renamed));
    Ok(undo)
}

pub(super) fn delete_archive_members(archive: &ArchiveLocation, members: &[PathBuf], cancel: &AtomicBool) -> io::Result<ArchiveRewind> {
    let destination = editable_path(archive)?;
    let members: Vec<_> = members.iter().map(|path| normalize_archive_inner_path(path)).collect();
    let first = members.first().ok_or_else(|| io::Error::other("Brak pozycji do usunięcia"))?.clone();
    update_archive_with_backup(&destination, first, cancel, |output| {
        let original = checked_manifest(&destination, cancel)?;
        check_members(archive, &original, &members)?;
        remove_members(&destination, output, &original, &members, cancel)
    })
}

fn editable_path(archive: &ArchiveLocation) -> io::Result<PathBuf> {
    if let Some(reason) = archive_folder_unavailable(archive) {
        return Err(io::Error::other(reason));
    }
    archive_write_path(&archive.archive_path)
}

fn relocated_member(path: &Path, old: &Path, new: &Path) -> Option<PathBuf> {
    let relative = path.strip_prefix(old).ok()?;
    Some(if relative.as_os_str().is_empty() { new.to_path_buf() } else { new.join(relative) })
}

impl AppState {
    unsafe fn apply_archive_edit(
        &mut self, title: &'static str, lines: Vec<String>,
        edit: impl FnOnce(&AtomicBool) -> io::Result<ArchiveRewind> + Send + 'static,
    ) -> Option<ArchiveRewind> {
        let (sender, completed) = mpsc::channel();
        let outcome = run_progress_dialog(self.hwnd, title, lines, Some(&self.nvda), ProgressDialogOptions::file_transfer(),
            move |window, events, canceled, conflicts| {
                let mut progress = ProgressReporter::new(events, window, canceled, title, ItemCounts::default(), conflicts);
                match edit(&progress.cancel_flag) {
                    Ok(undo) => {
                        let _ = sender.send(undo);
                        progress.finish("Archiwum zapisano", String::new(), WorkerOutcome::Success);
                    }
                    Err(error) if is_canceled_io_error(&error) => {
                        progress.finish("Anulowano zmianę archiwum", String::new(), WorkerOutcome::Canceled);
                    }
                    Err(error) => {
                        let message = format!("Nie zapisano archiwum. {error}");
                        progress.finish(&message, message.clone(), WorkerOutcome::Error(message.clone()));
                    }
                }
            });
        match outcome {
            Ok(WorkerOutcome::Canceled) => self.notify("anulowano"),
            Err(error) => self.report_error(error),
            _ => {}
        }
        completed.try_recv().ok()
    }

    fn record_archive_edit(&mut self, kind: Kind, undo: ArchiveRewind) {
        self.file_undo.record(kind, vec![UndoStep::Archive(Box::new(undo))], 1);
    }

    fn shows_archive(&self, panel: usize, path: &Path) -> bool {
        matches!(&self.panels[panel].location, PanelLocation::Archive(archive)
            if archive_write_path(&archive.archive_path).is_ok_and(|archive| archive == path))
    }

    pub(super) fn retarget_archive_panel(&mut self, panel: usize, old: &Path, new: &Path) -> Option<PathBuf> {
        let panel = &mut self.panels[panel];
        let preferred = panel.selected_entry().and_then(|entry| entry.path.as_deref())
            .and_then(|path| relocated_member(path, old, new));
        if let PanelLocation::Archive(archive) = &mut panel.location
            && let Some(inside) = relocated_member(&archive.inside_path, old, new)
        {
            archive.inside_path = inside;
        }
        panel.marked = std::mem::take(&mut panel.marked).into_iter()
            .map(|path| relocated_member(&path, old, new).unwrap_or(path)).collect();
        preferred
    }

    pub(super) fn leave_removed_archive_folder(&mut self, panel: usize, removed: &Path) {
        if let PanelLocation::Archive(archive) = &mut self.panels[panel].location
            && archive.inside_path.starts_with(removed)
        {
            archive.inside_path = removed.parent().unwrap_or(Path::new("")).to_path_buf();
        }
    }

    pub(super) unsafe fn create_folder_in_archive(&mut self, panel: usize, archive: ArchiveLocation) {
        let previous = self.panels[panel].selected_entry().and_then(|entry| entry.path.clone());
        let Some(name) = self.ask_until_accepted("", |app, typed, reason| {
            let name = show_input_dialog_again(app.hwnd, NEW_FOLDER_DIALOG, typed, Some(&app.nvda), reason);
            accepted_name(name, "Podaj samą nazwę folderu zgodną z zasadami Windows.")
        }) else {
            return self.notify("anulowano");
        };
        let info = vec![format!("Nowy folder {name}"), archive.archive_path.display().to_string()];
        let worker_name = name.clone();
        let Some(mut undo) = self.apply_archive_edit("Tworzenie folderu w archiwum", info,
            move |cancel| create_archive_folder(&archive, &worker_name, cancel)) else { return; };
        let cleared = self.clear_filter_hiding(panel, &name, EntryKind::Directory);
        for index in 0..self.panels.len() {
            if self.shows_archive(index, &undo.path) {
                self.start_panel_load(index, (index == panel).then(|| undo.first_member.clone()));
            }
        }
        if let Some(previous) = previous {
            undo.first_member = previous;
        }
        self.record_archive_edit(Kind::ArchiveFolder, undo);
        self.notify_named_item(format!("Utworzono folder {name}"), cleared);
    }

    pub(super) unsafe fn rename_in_archive(&mut self, panel: usize, archive: ArchiveLocation) {
        let Some(entry) = self.panels[panel].selected_entry().filter(|entry| entry.is_operable()) else { return; };
        let Some(source) = entry.path.clone() else { return; };
        let old_name = entry.name.clone();
        let kind = entry.kind;
        let Some(name) = self.ask_until_accepted(&old_name, |app, typed, reason| {
            let source = app.view_options.rename_source(&old_name, kind == EntryKind::File);
            let Some(input) = show_rename_dialog(app.hwnd, typed, source, Some(&app.nvda), reason) else {
                return Ok(None);
            };
            let name = complete_rename(source, &input);
            file_apps::validate_filename(&name).map_err(|message| Rejected::new(input, message))?;
            Ok(Some(name))
        }) else {
            return self.notify("anulowano");
        };
        if name == old_name {
            self.notify("Nazwa pozostała bez zmian");
            return;
        }
        let info = vec![format!("Element {old_name}"), format!("Nowa nazwa {name}"), archive.archive_path.display().to_string()];
        let Some(undo) = self.apply_archive_edit("Zmiana nazwy w archiwum", info,
            move |cancel| rename_archive_member(&archive, &source, &name, cancel)) else { return; };
        let (old, new) = undo.rename.as_ref().unwrap();
        let new_name = display_name(new);
        let cleared = self.clear_filter_hiding(panel, &new_name, kind);
        for index in 0..self.panels.len() {
            if self.shows_archive(index, &undo.path) {
                let preferred = self.retarget_archive_panel(index, old, new);
                self.start_panel_load(index, if index == panel { Some(new.clone()) } else { preferred });
            }
        }
        self.record_archive_edit(Kind::Rename, undo);
        if cleared {
            self.notify_named_item(format!("Zmieniono nazwę na {new_name}"), true);
        }
    }

    pub(super) unsafe fn delete_selected_archive(&mut self, panel: usize, archive: ArchiveLocation) {
        let targets = match self.current_targets(panel) {
            Ok(targets) => targets,
            Err(message) => return self.notify(message),
        };
        // Removing files from a solid block means packing the others again.
        if archive.archive_path.extension().is_some_and(|extension| extension.eq_ignore_ascii_case("7z"))
            && !self.unlock_panel_items(panel, &[])
        {
            return;
        }
        let info = vec![
            format!("Usuń z archiwum {}", confirmation_items(&targets)),
            format!("Archiwum {}{}", archive.archive_path.display(), archive_internal_display_path(&archive.inside_path)),
            "W tej sesji możesz użyć Ctrl+Z, aby przywrócić usunięte wpisy.".to_owned(),
        ];
        let buttons = vec![
            DialogButton { id: ID_DIALOG_OK, label: "&Usuń", is_default: true },
            DialogButton { id: ID_DIALOG_CANCEL, label: "&Anuluj", is_default: false },
        ];
        if show_choice_prompt(self.hwnd, "Usuń z archiwum", info.clone(), buttons, Some(&self.nvda)) != ID_DIALOG_OK {
            self.notify("anulowano");
            return;
        }
        let worker_targets = targets.clone();
        let Some(undo) = self.apply_archive_edit("Usuwanie z archiwum", info,
            move |cancel| delete_archive_members(&archive, &worker_targets, cancel)) else { return; };
        for index in 0..self.panels.len() {
            if index != panel && self.shows_archive(index, &undo.path) {
                for removed in &targets {
                    self.leave_removed_archive_folder(index, removed);
                    self.panels[index].marked.retain(|path| !path.starts_with(removed));
                }
                self.start_panel_load(index, None);
            }
        }
        self.record_archive_edit(Kind::ArchiveDelete, undo);
        if let Err(error) = self.refresh_after_deletion(panel, &targets.into_iter().collect()) {
            self.report_error(error);
        }
        self.notify_extra_result("Usunięto z archiwum");
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    #[ignore = "wymaga 7z.exe w PATH, uruchamiany osobno z kompilacją kandydata"]
    fn archive_entry_edits_undo_exact_versions_in_all_update_formats() {
        let root = unique_temp_file_path("AmigaFmTests", "archive-entry-edits").unwrap();
        let input = root.join("Źródło");
        let inside = Path::new("Rozdział");
        let base = input.join(inside);
        fs::create_dir_all(base.join("Folder")).unwrap();
        fs::write(base.join("A.txt"), b"delete this entry").unwrap();
        fs::write(base.join("Folder/Żółć.txt"), b"preserve nested data when renaming").unwrap();
        fs::write(base.join("Zachowaj.txt"), b"unrelated data").unwrap();
        let cancel = AtomicBool::new(false);
        for extension in ["zip", "7z", "tar", "wim"] {
            let path = root.join(format!("Próba.{extension}"));
            archive_incoming::add_without_history(&ArchiveLocation::root(path.clone()), std::slice::from_ref(&base),
                &input, &cancel).unwrap();
            let archive = ArchiveLocation { archive_path: path.clone(), inside_path: inside.to_path_buf() };
            let stream = PathBuf::from(format!("{}:AmigaFM-test", path.display()));
            fs::write(&stream, b"archive metadata").unwrap();
            let before = fs::read(&path).unwrap();
            let dir = create_archive_folder(&archive, "Nowy", &cancel).unwrap();
            let after_create = fs::read(&path).unwrap();
            let err = rename_archive_member(&archive, &inside.join("A.txt"), "zachowaj.txt", &cancel).err().unwrap();
            assert_eq!(err.kind(), io::ErrorKind::AlreadyExists);
            assert_eq!(fs::read(&path).unwrap(), after_create);

            let renamed = rename_archive_member(&archive, &inside.join("Folder"), "Nazwa", &cancel).unwrap();
            let after_rename = fs::read(&path).unwrap();
            let case = rename_archive_member(&archive, &inside.join("Nazwa"), "nazwa", &cancel)
                .unwrap_or_else(|error| panic!("{extension}: {error}"));
            let after_case = fs::read(&path).unwrap();
            let member = inside.join("nazwa/Żółć.txt");
            assert_eq!(read_7z_item_prefix(&path, &member, Some(34), 128, &cancel).unwrap(), b"preserve nested data when renaming");
            let selected = [inside.join("nazwa"), inside.join("A.txt")];
            let deletion = delete_archive_members(&archive, &selected, &cancel).unwrap();
            let after_delete = checked_manifest(&path, &cancel).unwrap();
            assert!(!after_delete.keys().any(|entry| selected.iter().any(|item| entry.starts_with(item))));
            assert!(after_delete.contains_key(&inside.join("Zachowaj.txt")));
            assert_eq!(fs::read(&stream).unwrap(), b"archive metadata");
            for (step, expected) in [(deletion, after_case), (case, after_rename), (renamed, after_create), (dir, before)] {
                assert!(matches!(step.restore(&cancel), Ok(OperationResult::Done)), "{extension}");
                assert_eq!(fs::read(&path).unwrap(), expected, "{extension}");
            }
            assert_eq!(fs::read(&stream).unwrap(), b"archive metadata");
        }
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    #[ignore = "wymaga 7z.exe w PATH, uruchamiany osobno z kompilacją kandydata"]
    fn archive_edit_can_rename_and_remove_an_implicit_folder_without_affecting_neighbors() {
        let root = unique_temp_file_path("AmigaFmTests", "archive-implicit-edit").unwrap();
        fs::create_dir(&root).unwrap();
        let path = root.join("Próba.zip");
        let mut writer = zip::ZipWriter::new(fs::File::create(&path).unwrap());
        for name in ["Folder/Próba.txt", "Folder sąsiedni/Próba.txt", "Zachowaj.txt"] {
            writer.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
            writer.write_all(b"fixture contents").unwrap();
        }
        writer.finish().unwrap();
        let before = fs::read(&path).unwrap();
        let archive = ArchiveLocation::root(path.clone());
        let cancel = AtomicBool::new(false);
        let renamed = rename_archive_member(&archive, Path::new("Folder"), "Nowy", &cancel).unwrap();
        let after = checked_manifest(&path, &cancel).unwrap();
        assert!(after.contains_key(Path::new("Nowy/Próba.txt")));
        assert!(after.contains_key(Path::new("Folder sąsiedni/Próba.txt")));
        let unchanged = fs::read(&path).unwrap();
        let removed = [PathBuf::from("Nowy")];
        let err = delete_archive_members(&archive, &removed, &AtomicBool::new(true)).err().unwrap();
        assert_eq!(err.kind(), io::ErrorKind::Interrupted);
        assert_eq!(fs::read(&path).unwrap(), unchanged);
        let deletion = delete_archive_members(&archive, &removed, &cancel).unwrap();
        let after = checked_manifest(&path, &cancel).unwrap();
        assert!(!after.keys().any(|path| path.starts_with("Nowy")));
        assert!(after.contains_key(Path::new("Folder sąsiedni/Próba.txt")));
        assert!(matches!(deletion.restore(&cancel), Ok(OperationResult::Done)));
        assert!(matches!(renamed.restore(&cancel), Ok(OperationResult::Done)));
        assert_eq!(fs::read(&path).unwrap(), before);
        drop((deletion, renamed));
        fs::remove_dir_all(&root).unwrap();
    }
}

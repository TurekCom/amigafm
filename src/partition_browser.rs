use crate::{
    AppState, EntryKind, PanelAction, PanelEntry, PanelLocation, PanelModel, WorkerOutcome,
    partition_reader,
    partitions::{self, Partition, Role},
    run_simple_worker_dialog, show_info_prompt, show_input_dialog,
};
use crate::{
    DialogButton, ID_DIALOG_CANCEL, ID_DIALOG_OK,
    clipboard_files::{
        self, AppClipboardState, ClipboardEntry, ClipboardOperation, RemoteClipboardStaging,
    },
    partition_reader::{Item, Key},
    partition_write::{self, Add},
    show_choice_prompt,
};
use inodex::filesystem::FileKind;
use std::{io, path::PathBuf, sync::Arc};
use windows_sys::Win32::System::DataExchange::GetClipboardSequenceNumber;

#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) struct Location {
    disk: Arc<Partition>,
    trail: Vec<(String, Key)>,
}

#[derive(Clone)]
pub(super) struct Status {
    format: String,
    root: Key,
    writable: bool,
    dirty: bool,
}

pub(super) struct Row {
    item: Item,
    pub(super) mark: PathBuf,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum List {
    Disks,
    Wsl,
}

pub(super) enum Target {
    Disk(Partition, Option<partitions::NativeVolume>),
    Mounted(partitions::MountedExt),
    Driver,
    Wsl,
    Distribution(String, PathBuf),
}

impl List {
    pub(super) fn title(self) -> &'static str {
        match self {
            Self::Disks => partitions::TITLE,
            Self::Wsl => "Systemy plików uruchomionych dystrybucji WSL",
        }
    }

    pub(super) fn parent_entry(self) -> PanelEntry {
        match self {
            Self::Disks => PanelEntry::go_to_drives(),
            Self::Wsl => PanelEntry {
                kind: EntryKind::Parent,
                name: "Wróć do listy partycji".into(),
                ..PanelEntry::loading()
            },
        }
    }

    pub(super) fn read(self) -> io::Result<Vec<PanelEntry>> {
        match self {
            Self::Disks => {
                let disks = partitions::discover()?.into_iter().map(|p| {
                    let native = p.native();
                    Target::Disk(p, native)
                });
                let mounted = partitions::mounted_ext_drives()
                    .into_iter()
                    .map(Target::Mounted);
                Ok(Self::disk_rows(disks.chain(mounted)))
            }
            Self::Wsl => {
                let mut entries: Vec<_> = partitions::running_wsl()?
                    .into_iter()
                    .map(|(name, path)| Target::Distribution(name, path).entry())
                    .collect();
                if entries.is_empty() {
                    entries.push(PanelEntry {
                        kind: EntryKind::EmptyFolder,
                        name: "Brak uruchomionych dystrybucji WSL".into(),
                        ..PanelEntry::loading()
                    });
                }
                Ok(entries)
            }
        }
    }

    fn disk_rows(targets: impl Iterator<Item = Target>) -> Vec<PanelEntry> {
        let mut rows: Vec<_> = targets.map(Target::entry).collect();
        if rows.is_empty() {
            rows.push(PanelEntry {
                name: "Nie znaleziono partycji dysków".into(),
                kind: EntryKind::EmptyFolder,
                ..PanelEntry::loading()
            });
        }
        rows.extend([Target::Driver.entry(), Target::Wsl.entry()]);
        rows
    }
}

fn disk_label(p: &Partition, volume: Option<&partitions::NativeVolume>) -> String {
    let access = match (p.offline, p.role(), volume) {
        (true, _, _) | (_, Role::NotFiles(_), _) => "brak dostępu do plików".into(),
        (_, _, Some(v)) => format!(
            "{}; {}",
            v.fs,
            if v.readonly {
                "tylko odczyt"
            } else {
                "odczyt i zapis przez sterownik"
            }
        ),
        (_, Role::Protected(_), _) => "chroniona; tylko odczyt".into(),
        _ if p.offline_write_candidate() => {
            "sprawdź format; możliwość dodawania na zgodnym ext4".into()
        }
        _ => "sprawdź system plików; czytnik tylko do odczytu".into(),
    };
    format!("{}; {access}", p.label())
}

impl Target {
    fn entry(self) -> PanelEntry {
        let name = match &self {
            Self::Disk(p, v) => disk_label(p, v.as_ref()),
            Self::Mounted(v) => format!(
                "Zamontowany wolumin ext: {} {}, {}",
                v.path.display(),
                v.name,
                if v.readonly {
                    "tylko odczyt"
                } else {
                    "odczyt i zapis"
                }
            ),
            Self::Driver => "Sterownik ext4 w Windows: instalacja i montowanie".into(),
            Self::Wsl => List::Wsl.title().into(),
            Self::Distribution(name, _) => name.clone(),
        };
        PanelEntry {
            name,
            kind: EntryKind::PartitionTarget,
            partition_target: Some(Arc::new(self)),
            ..PanelEntry::loading()
        }
    }
}

impl Location {
    fn new(disk: Partition) -> Self {
        Self {
            disk: Arc::new(disk),
            trail: Vec::new(),
        }
    }

    pub(super) fn label(&self, status: Option<&Status>) -> String {
        let path = self
            .trail
            .iter()
            .map(|(name, _)| name.as_str())
            .collect::<Vec<_>>()
            .join("/");
        let mode = match status {
            None => "ładowanie",
            Some(s) if s.dirty => "tylko odczyt, dziennik wymaga odtworzenia",
            Some(s) if s.writable => "można dodawać pliki i katalogi",
            Some(_) => "tylko odczyt",
        };
        format!(
            "Dysk {}, partycja {}, {} /{path}, {mode}",
            self.disk.disk,
            self.disk.number,
            status.map_or("", |s| s.format.as_str())
        )
    }

    pub(super) fn parent_entry(&self) -> PanelEntry {
        if self.trail.is_empty() {
            PanelEntry {
                name: "Wróć do listy partycji".into(),
                kind: EntryKind::Partitions,
                ..PanelEntry::loading()
            }
        } else {
            PanelEntry {
                name: "..".into(),
                kind: EntryKind::Parent,
                ..PanelEntry::loading()
            }
        }
    }

    pub(super) fn read(&self) -> io::Result<(Status, Vec<PanelEntry>)> {
        let list = partition_reader::list(&self.disk, self.trail.last().map(|(_, key)| key))?;
        let status = Status {
            root: list.root,
            format: list.format,
            dirty: list.dirty,
            writable: !list.dirty && list.writable_format && self.disk.offline_write_candidate(),
        };
        Ok((status, list.entries.into_iter().map(Self::entry).collect()))
    }

    fn entry(item: Item) -> PanelEntry {
        let kind = if item.kind == FileKind::Directory {
            EntryKind::Directory
        } else {
            EntryKind::File
        };
        let name = match item.kind {
            FileKind::Directory | FileKind::File => item.name.clone(),
            _ => format!("{}, dowiązanie lub plik specjalny", item.name),
        };
        // A selection key is not a Windows filename. Never expose it via PanelEntry::path.
        let bytes = item
            .raw_name
            .as_deref()
            .unwrap_or_else(|| item.name.as_bytes());
        use std::fmt::Write as _;
        let mut token = String::with_capacity(bytes.len() * 2);
        for b in bytes {
            write!(token, "{b:02x}").expect("String write");
        }
        let mark = PathBuf::from(token);
        PanelEntry {
            name,
            kind,
            size_bytes: (item.kind == FileKind::File).then_some(item.size),
            type_label: (item.kind == FileKind::File).then(|| crate::infer_file_type(&item.name)),
            partition_row: Some(Arc::new(Row { item, mark })),
            ..PanelEntry::loading()
        }
    }
}

impl PanelModel {
    pub(super) fn partition_writable(&self) -> bool {
        matches!(&self.location, PanelLocation::Partition(_))
            && self.partition_status.as_ref().is_some_and(|s| s.writable)
    }

    fn partition_items(&self) -> Vec<Item> {
        if self.marked.is_empty() {
            self.selected_entry()
                .filter(|e| e.is_markable())
                .and_then(|e| e.partition_row.as_ref())
                .map(|r| r.item.clone())
                .into_iter()
                .collect()
        } else {
            self.visible_entries()
                .filter_map(|e| e.partition_row.as_ref())
                .filter(|r| self.marked.contains(&r.mark))
                .map(|r| r.item.clone())
                .collect()
        }
    }
}

impl Row {
    pub(super) fn markable(&self) -> bool {
        matches!(self.item.kind, FileKind::Directory | FileKind::File)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn empty_inventory_explains_why_only_tools_are_available() {
        let rows = List::disk_rows(std::iter::empty());
        assert_eq!(rows.len(), 3);
        assert_eq!(
            rows[0].accessible_label(false, Default::default(), None),
            "Nie znaleziono partycji dysków"
        );
        assert!(!rows[0].is_operable());
        assert!(matches!(
            rows[1].partition_target.as_deref(),
            Some(Target::Driver)
        ));
        assert!(matches!(
            rows[2].partition_target.as_deref(),
            Some(Target::Wsl)
        ));
    }

    #[test]
    fn inventory_navigation_uses_panel_rows_not_windows_paths() {
        let disks = PanelLocation::PartitionList(List::Disks);
        let wsl = PanelLocation::PartitionList(List::Wsl);
        assert_eq!(
            PanelModel::base_entries(&disks)[0].kind,
            EntryKind::GoToDrives
        );
        assert_eq!(PanelModel::base_entries(&wsl)[0].kind, EntryKind::Parent);
        assert!(!disks.can_sort() && !wsl.can_sort());
        for target in [
            Target::Driver,
            Target::Wsl,
            Target::Distribution("Linux".into(), r"\\wsl.localhost\Linux".into()),
        ] {
            let entry = target.entry();
            assert_eq!(entry.kind, EntryKind::PartitionTarget);
            assert!(!entry.is_operable() && entry.path.is_none());
            assert_eq!(
                entry.accessible_label(false, Default::default(), None),
                entry.name
            );
            assert!(entry.partition_target.is_some());
        }
    }

    fn file(name: &[u8]) -> PanelEntry {
        Location::entry(Item {
            key: Key::Ext(name.to_vec()),
            name: String::from_utf8_lossy(name).into_owned(),
            raw_name: Some(name.to_vec()),
            kind: FileKind::File,
            size: 12,
        })
    }

    #[test]
    fn partition_rows_keep_unix_identity_out_of_windows_file_operations() {
        let a = file(b"name\x80");
        let b = file(b"name\x81");
        assert_eq!(a.name, b.name);
        assert_ne!(a.mark_key(), b.mark_key());
        assert!(a.path.is_none() && b.path.is_none());
        let mut panel =
            PanelModel::new("Test", PanelLocation::Drives, PathBuf::new(), false).unwrap();
        panel.entries = vec![a, b];
        panel.selected = 1;
        panel
            .marked
            .insert(panel.entries[0].mark_key().unwrap().clone());
        assert_eq!(
            panel.partition_items()[0].raw_name.as_deref(),
            Some(b"name\x80".as_slice())
        );
        panel.marked.clear();
        assert_eq!(
            panel.partition_items()[0].raw_name.as_deref(),
            Some(b"name\x81".as_slice())
        );
    }
}

impl AppState {
    unsafe fn visit_partition_view(
        &mut self,
        panel: usize,
        location: PanelLocation,
        selected: Option<(EntryKind, String)>,
    ) {
        let p = &mut self.panels[panel];
        p.location = location;
        p.search_state = None;
        p.marked.clear();
        p.range_selection = None;
        self.start_panel_load(panel, None);
        self.panels[panel].pending_select = None;
        self.panels[panel].pending_key = selected;
        self.focus_panel(panel, false);
    }

    pub(super) unsafe fn show_partitions(&mut self, panel: usize) {
        self.visit_partition_view(panel, PanelLocation::PartitionList(List::Disks), None);
    }

    pub(super) unsafe fn partition_list_up(&mut self, panel: usize, list: List) {
        let (location, selected) = match list {
            List::Disks => (
                PanelLocation::Drives,
                (EntryKind::Partitions, partitions::TITLE.into()),
            ),
            List::Wsl => (
                PanelLocation::PartitionList(List::Disks),
                (EntryKind::PartitionTarget, List::Wsl.title().into()),
            ),
        };
        self.visit_partition_view(panel, location, Some(selected));
    }

    pub(super) unsafe fn open_partition_target(
        &mut self,
        panel: usize,
        target: &Target,
    ) -> io::Result<()> {
        match target {
            Target::Driver => self.ext4_driver_options()?,
            Target::Wsl => {
                self.visit_partition_view(panel, PanelLocation::PartitionList(List::Wsl), None)
            }
            Target::Distribution(_, path) => self.open_local_location(panel, path.clone(), None),
            Target::Mounted(selected) => {
                if !partitions::mounted_ext_drives().contains(selected) {
                    return Err(io::Error::other(
                        "Zamontowany wolumin zmienił się. Odśwież listę partycji.",
                    ));
                }
                self.open_local_location(panel, selected.path.clone(), None);
            }
            Target::Disk(p, native) => {
                if p.offline || matches!(p.role(), Role::NotFiles(_)) {
                    show_info_prompt(self.hwnd, "Informacja o partycji", vec![p.label(), "To nie jest dostępny samodzielny system plików. Amiga FM nie będzie go modyfikować.".into()], Some(&self.nvda));
                } else if let Some(volume) = native {
                    let now = p
                        .native()
                        .filter(|v| {
                            v.path == volume.path
                                && v.fs == volume.fs
                                && v.readonly == volume.readonly
                        })
                        .ok_or_else(|| {
                            io::Error::other(
                                "Dostęp do woluminu zmienił się. Odśwież listę partycji.",
                            )
                        })?;
                    self.open_local_location(panel, now.path, None);
                } else {
                    self.visit_partition(panel, Location::new(p.clone()), None);
                }
            }
        }
        Ok(())
    }

    unsafe fn ext4_driver_options(&mut self) -> io::Result<()> {
        let installed = crate::panel_navigation::windows_folder(
            &windows::Win32::UI::Shell::FOLDERID_ProgramFiles,
        )
        .ok()
        .map(|p| p.join("Ext4Windows").join("ext4windows.exe"))
        .filter(|p| p.is_file());
        let (label, text) = if installed.is_some() {
            (
                "&Otwórz Ext4Windows",
                "Wybierz partycję w Ext4Windows. Po zamontowaniu wybierz jej literę na liście dysków w Amiga FM.",
            )
        } else {
            (
                "&Strona pobierania",
                "Opcja w instalatorze Amiga FM instaluje bezpłatny Ext4Windows z WinFsp (Windows x64). Możesz też otworzyć oficjalną stronę wydania. Jeśli program zainstalowano w innym folderze, otwórz go z menu Start.",
            )
        };
        let reply = show_choice_prompt(self.hwnd, "Sterownik ext4 w Windows", vec![text.into(),
            "Montowanie do zapisu wymaga kopii zapasowej i całkowicie wyłączonego Linuksa. Amiga FM nie podłącza żadnej partycji automatycznie.".into()],
            vec![DialogButton { id: ID_DIALOG_CANCEL, label: "&Wróć", is_default: true }, DialogButton { id: ID_DIALOG_OK, label, is_default: false }], Some(&self.nvda));
        if reply == ID_DIALOG_OK {
            if let Some(exe) = installed {
                crate::open_with_system(&exe)?;
            } else {
                crate::open_with_system_target(
                    "https://github.com/Mateuscruz19/Ext4Windows/releases/tag/v1.3.0",
                )?;
            }
        }
        Ok(())
    }

    unsafe fn visit_partition(
        &mut self,
        panel: usize,
        location: Location,
        selected: Option<(EntryKind, String)>,
    ) {
        self.visit_partition_view(panel, PanelLocation::Partition(location), selected);
    }

    pub(super) unsafe fn partition_up(&mut self, panel: usize, mut location: Location) {
        if let Some((name, _)) = location.trail.pop() {
            self.visit_partition(panel, location, Some((EntryKind::Directory, name)));
        } else {
            self.visit_partition_view(
                panel,
                PanelLocation::PartitionList(List::Disks),
                Some((EntryKind::PartitionTarget, disk_label(&location.disk, None))),
            );
        }
    }

    pub(super) unsafe fn partition_open(&mut self, panel: usize, mut location: Location) {
        let Some(entry) = self.panels[panel].selected_entry() else {
            return;
        };
        let Some(row) = entry.partition_row.clone() else {
            if matches!(entry.kind, EntryKind::Parent | EntryKind::Partitions) {
                self.partition_up(panel, location);
            }
            return;
        };
        let item = &row.item;
        match item.kind {
            FileKind::Directory => {
                if location.trail.len() >= 64
                    || location.trail.iter().any(|(_, k)| *k == item.key)
                    || self.panels[panel]
                        .partition_status
                        .as_ref()
                        .is_some_and(|s| s.root == item.key)
                {
                    self.report_error("Cykliczny lub zbyt głęboki katalog.");
                    return;
                }
                location.trail.push((item.name.clone(), item.key.clone()));
                self.visit_partition(panel, location, None);
            }
            FileKind::File => {
                if let Err(e) = self.export_partition_item(panel, &location.disk, item) {
                    self.report_error(e);
                }
            }
            _ => self.notify("Czytnik nie otwiera dowiązań ani plików specjalnych."),
        }
    }

    pub(super) unsafe fn partition_operation(&mut self, panel: usize, action: PanelAction) -> bool {
        let p = &self.panels[panel];
        let PanelLocation::Partition(location) = &p.location else {
            return false;
        };
        let location = location.clone();
        let result = match action {
            PanelAction::ExitSearch => {
                self.partition_up(panel, location);
                return true;
            }
            PanelAction::ClipboardCopy | PanelAction::Copy => {
                let items = p.partition_items();
                if items.is_empty() {
                    self.notify("Wybierz plik lub katalog.");
                    return true;
                }
                self.copy_partition_items(
                    panel,
                    &location.disk,
                    &items,
                    action == PanelAction::ClipboardCopy,
                )
            }
            PanelAction::ClipboardPaste | PanelAction::NewFolder => {
                let Some(status) = p.partition_status.as_ref().filter(|s| s.writable) else {
                    self.notify("Ta partycja jest tylko do odczytu.");
                    return true;
                };
                let Key::Ext(path) = location
                    .trail
                    .last()
                    .map(|(_, key)| key)
                    .unwrap_or(&status.root)
                else {
                    return true;
                };
                let path = path.clone();
                match self.add_partition_item(
                    &location.disk,
                    &path,
                    action == PanelAction::NewFolder,
                ) {
                    Ok(true) => {
                        self.start_panel_load(panel, None);
                        Ok(())
                    }
                    Ok(false) => Ok(()),
                    Err(e) => Err(e),
                }
            }
            _ => return false,
        };
        if let Err(e) = result {
            self.report_error(e);
        }
        true
    }

    unsafe fn copy_partition_items(
        &mut self,
        panel: usize,
        p: &Partition,
        items: &[Item],
        clipboard: bool,
    ) -> io::Result<()> {
        for item in items {
            partition_reader::component(&item.name)?;
        }
        let sequence = GetClipboardSequenceNumber();
        let names = items
            .iter()
            .map(|e| PathBuf::from(&e.name))
            .collect::<Vec<_>>();
        let stage = RemoteClipboardStaging::new(&names)?;
        let dest = stage.directory.clone();
        let paths = names.iter().map(|n| dest.join(n)).collect::<Vec<_>>();
        let selected = items.to_vec();
        let part = p.clone();
        let outcome = run_simple_worker_dialog(
            self.hwnd,
            "Kopiowanie z partycji",
            vec![format!(
                "Przygotowanie: {}",
                crate::summarize_targets(&names)
            )],
            Some(&self.nvda),
            move |stop| {
                selected
                    .iter()
                    .try_for_each(|item| partition_reader::export(&part, item, &dest, stop))
            },
            None,
        )?;
        if !matches!(outcome, WorkerOutcome::Success) {
            return Ok(());
        }
        if clipboard {
            if let Some(seq) = clipboard_files::publish(
                self.hwnd,
                &paths,
                ClipboardOperation::Copy,
                Some(sequence),
            )? {
                let (root, _) = stage.keep();
                self.clear_internal_clipboard();
                self.clipboard = Some(AppClipboardState {
                    operation: ClipboardOperation::Copy,
                    source_panel_index: None,
                    source_remote: None,
                    entries: paths
                        .into_iter()
                        .map(|p| ClipboardEntry {
                            source: p.clone(),
                            system: p,
                        })
                        .collect(),
                    staging_dir: Some(root),
                    clipboard_sequence: seq,
                });
                self.notify(format!(
                    "Skopiowano do schowka: {}",
                    crate::summarize_targets(&names)
                ));
            } else {
                self.notify("Schowek zmienił się. Zachowano jego zawartość.");
            }
        } else {
            self.transfer_targets(
                None,
                crate::transfer_destinations::Destination::Panel(1 - panel),
                None,
                paths,
                false,
                true,
            );
        }
        Ok(())
    }

    unsafe fn add_partition_item(
        &mut self,
        p: &Partition,
        path: &[u8],
        new_folder: bool,
    ) -> io::Result<bool> {
        let (request, info) = if new_folder {
            let Some(name) = show_input_dialog(
                self.hwnd,
                "Utwórz katalog ext4",
                "Nazwa nowego katalogu",
                "",
                Some(&self.nvda),
            ) else {
                return Ok(false);
            };
            partition_reader::component(&name)?;
            let info = format!("Utwórz nowy katalog: {name}");
            (Add::Folder(name), info)
        } else {
            let Some(clip) = clipboard_files::read(self.hwnd)? else {
                self.notify("W schowku nie ma plików ani katalogów.");
                return Ok(false);
            };
            if clip.operation == ClipboardOperation::Move
                || self.clipboard.as_ref().is_some_and(|c| {
                    c.clipboard_sequence == clip.clipboard_sequence
                        && c.operation == ClipboardOperation::Move
                })
            {
                self.notify("Wklejanie na ext4 nie usuwa źródeł. Skopiuj elementy przez Ctrl+C zamiast wycinać.");
                return Ok(false);
            }
            let sources: Vec<_> = clip.entries.into_iter().map(|e| e.system).collect();
            let info = format!(
                "Wklej: {}. Nie zastępuje istniejących elementów.",
                crate::summarize_targets(&sources)
            );
            (Add::Copy(sources), info)
        };
        self.confirm_partition_add(p, path, request, info)
    }

    pub(super) unsafe fn copy_into_partition(&mut self, panel: usize, sources: Vec<PathBuf>) {
        let p = &self.panels[panel];
        let PanelLocation::Partition(location) = &p.location else {
            return;
        };
        let Some(status) = p.partition_status.as_ref().filter(|s| s.writable) else {
            self.notify("Ta partycja jest tylko do odczytu.");
            return;
        };
        let Key::Ext(path) = location
            .trail
            .last()
            .map(|(_, key)| key)
            .unwrap_or(&status.root)
        else {
            return;
        };
        let (disk, path) = (location.disk.clone(), path.clone());
        let description = format!(
            "Kopiuj: {}. Nie zastępuje istniejących elementów.",
            crate::summarize_targets(&sources)
        );
        match self.confirm_partition_add(&disk, &path, Add::Copy(sources), description) {
            Ok(true) => {
                self.start_panel_load(panel, None);
                self.focus_panel(panel, true);
            }
            Ok(false) => (),
            Err(e) => self.report_error(e),
        }
    }

    unsafe fn confirm_partition_add(
        &mut self,
        p: &Partition,
        path: &[u8],
        request: Add,
        info: String,
    ) -> io::Result<bool> {
        let where_to = format!("{}, katalog {}", p.label(), String::from_utf8_lossy(path));
        if show_choice_prompt(self.hwnd, "Zapis na partycji ext4", vec![where_to.clone(), info.clone(),
            "Tryb testowy. Kontynuuj tylko z aktualną kopią zapasową i po pełnym wyłączeniu Linuksa, nie po hibernacji. Po rozpoczęciu zatwierdzania nie odłączaj dysku.".into()],
            vec![DialogButton { id: ID_DIALOG_CANCEL, label: "&Anuluj", is_default: true }, DialogButton { id: ID_DIALOG_OK, label: "&Zapisz", is_default: false }], Some(&self.nvda)) != ID_DIALOG_OK { return Ok(false); }
        let part = p.clone();
        let key = path.to_vec();
        let outcome = run_simple_worker_dialog(
            self.hwnd,
            "Zapis na ext4",
            vec![
                info,
                where_to,
                "Przygotowanie i sprawdzanie danych przed zapisem.".into(),
            ],
            Some(&self.nvda),
            move |stop| partition_write::execute(&part, &key, &request, stop),
            Some("Zakończono zapis na ext4."),
        )?;
        Ok(matches!(outcome, WorkerOutcome::Success))
    }

    unsafe fn export_partition_item(
        &mut self,
        panel: usize,
        p: &Partition,
        entry: &Item,
    ) -> io::Result<()> {
        let initial = self.panels[1 - panel]
            .current_dir()
            .map(|p| p.to_string_lossy().into_owned())
            .unwrap_or_default();
        let Some(dest) = show_input_dialog(
            self.hwnd,
            &format!("Kopiuj: {}", entry.name),
            "Istniejący katalog docelowy",
            &initial,
            Some(&self.nvda),
        ) else {
            return Ok(());
        };
        let dest = PathBuf::from(dest.trim());
        if !dest.is_absolute() {
            self.report_error("Podaj pełną ścieżkę katalogu docelowego.");
            return Ok(());
        }
        let item = entry.clone();
        let part = p.clone();
        let target = dest.join(&item.name);
        let result = run_simple_worker_dialog(
            self.hwnd,
            "Kopiowanie z partycji",
            vec![
                format!("Źródło: {}", item.name),
                format!("Cel: {}", dest.display()),
            ],
            Some(&self.nvda),
            move |cancel| partition_reader::export(&part, &item, &dest, cancel),
            Some("Kopiowanie z partycji zakończone."),
        )?;
        if matches!(result, WorkerOutcome::Success)
            && self.panels[1 - panel].current_dir() == target.parent()
        {
            self.refresh_and_keep(1 - panel, Some(&target))
                .map_err(io::Error::other)?;
        }
        Ok(())
    }
}

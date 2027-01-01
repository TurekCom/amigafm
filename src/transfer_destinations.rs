use super::*;
use command_picker::{Entry, Mode, Target};

const HISTORY_LIMIT: usize = 15;
const FOLDER_UNAVAILABLE: &str = "Folder docelowy jest niedostępny";

pub(super) enum Destination {
    Panel(usize),
    Folder(PathBuf),
    CloudFolder(cloud_folders::CopyFolder),
    Remote(Box<RemoteLocation>),
}

#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "snake_case")]
pub(super) enum SavedTransferFolder {
    Local { path: PathBuf },
    Remote { profile_id: String, path: PathBuf },
}

impl SavedTransferFolder {
    pub(super) fn from_remote(remote: &RemoteLocation) -> Option<Self> {
        let profile_id = &remote.original_resource.profile_id;
        if profile_id.is_empty() {
            return None;
        }
        Some(Self::Remote { profile_id: profile_id.clone(), path: remote.path.clone() })
    }

    pub(super) fn local_path(&self) -> Option<&Path> {
        match self {
            Self::Local { path } => Some(path),
            Self::Remote { .. } => None,
        }
    }

    fn same_folder(&self, other: &Self) -> bool {
        match (self.local_path(), other.local_path()) {
            (Some(left), Some(right)) => same_path(left, right),
            _ => self == other,
        }
    }
}

/// Why items cannot be transferred into the folder they are already in. Asking for
/// confirmation or counting their contents first would only waste the user's time.
pub(super) fn same_folder(
    targets: &[PathBuf], source: Option<&RemoteLocation>, folder: &Path, destination: Option<&RemoteLocation>,
    between_panels: bool,
) -> Option<&'static str> {
    let taken = |target: &PathBuf| target.parent().is_some_and(|parent| match (source, destination) {
        (None, None) => same_path(parent, folder),
        (Some(source), Some(destination)) => {
            source.resource.stable_key() == destination.resource.stable_key() && parent == folder
        }
        _ => false,
    });
    if !targets.iter().any(taken) {
        None
    } else if between_panels && targets.iter().all(taken) {
        Some("W obu panelach jest ten sam folder. Otwórz w drugim panelu folder docelowy.")
    } else {
        Some("Źródło i cel są takie same")
    }
}

pub(super) fn same_path(left: &Path, right: &Path) -> bool {
    left == right
        || left
            .to_string_lossy()
            .eq_ignore_ascii_case(&right.to_string_lossy())
}

#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub(super) struct SavedTransferUse {
    #[serde(flatten)]
    pub(super) folder: SavedTransferFolder,
    #[serde(default)]
    pub(super) successful_transfers: u32,
}

fn add_to_history(history: &mut Vec<SavedTransferUse>, folder: SavedTransferFolder) {
    let previous_uses = history.iter().position(|entry| entry.folder.same_folder(&folder))
        .map_or(0, |index| history.remove(index).successful_transfers);
    history.insert(0, SavedTransferUse {
        folder,
        successful_transfers: previous_uses.saturating_add(1),
    });
    history.truncate(HISTORY_LIMIT);
}

fn ranked_transfer_uses(history: &[SavedTransferUse]) -> Vec<&SavedTransferUse> {
    let mut ranked = history.iter().filter(|entry| entry.successful_transfers != 0).collect::<Vec<_>>();
    ranked.sort_by_key(|entry| std::cmp::Reverse(entry.successful_transfers));
    ranked
}

fn distinguish_folder_names(rows: &mut [Entry]) {
    let mut names = std::collections::HashMap::new();
    for row in rows.iter().filter(|row| matches!(row.target, Target::Choice(_))) {
        *names.entry(row.label.to_lowercase()).or_insert(0) += 1;
    }
    for row in rows.iter_mut() {
        if matches!(row.target, Target::Choice(_))
            && names.get(&row.label.to_lowercase()).copied().unwrap_or(0) > 1
            && let Some(address) = &row.search_name
        {
            row.label.push_str(", ");
            row.label.push_str(address);
        }
    }
}

impl AppState {
    pub(super) unsafe fn choose_transfer_destination(
        &mut self,
        panel_index: usize,
        moving: bool,
    ) -> Option<Destination> {
        let mut preferred = None;
        let mut show_frequent = false;
        loop {
            let other = 1 - panel_index;
            let mut rows = Vec::new();
            let mut choices = Vec::new();
            let mut add_folder = |label, address, destination| {
                rows.push(Entry {
                    search_name: Some(address),
                    label,
                    target: Target::Choice(choices.len()),
                });
                choices.push(destination);
            };
            let history = &self.settings.recent_transfer_destinations;
            let frequent_folders: Vec<_> = ranked_transfer_uses(history)
                .into_iter()
                .filter_map(|entry| self.resolve_transfer_folder(&entry.folder))
                .collect();
            if show_frequent {
                for (destination, label, address) in frequent_folders {
                    add_folder(label, address, destination);
                }
            } else {
                self.add_regular_transfer_folders(other, &mut add_folder);
                rows.push(Entry {
                    search_name: None,
                    label: "Wpisz ścieżkę folderu…".into(),
                    target: Target::TypeTransferFolder,
                });
                if !frequent_folders.is_empty() {
                    rows.push(Entry {
                        search_name: None,
                        label: "Najczęściej używane cele…".into(),
                        target: Target::FrequentTransferFolders,
                    });
                }
                if !history.is_empty() {
                    rows.push(Entry {
                        search_name: None,
                        label: "Wyczyść historię celów transferów…".into(),
                        target: Target::ClearTransferHistory,
                    });
                }
            }
            distinguish_folder_names(&mut rows);
            let announcement = self.take_window_speech();
            let target = match command_picker::show_again_at(
                self.hwnd,
                Mode::TransferDestinations { frequent: show_frequent, moving },
                &rows,
                preferred,
                &self.nvda,
                announcement.as_deref(),
            ) {
                Ok(Some(target)) => target,
                Ok(None) if show_frequent => {
                    show_frequent = false;
                    preferred = Some(Target::FrequentTransferFolders);
                    continue;
                }
                Ok(None) => return None,
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
            };
            match target {
                Target::FrequentTransferFolders => {
                    show_frequent = true;
                    preferred = Some(Target::Choice(0));
                }
                Target::Choice(index) => {
                    let destination = choices.into_iter().nth(index)?;
                    match destination {
                        Destination::Folder(ref path) if !self.verify_transfer_folder(self.hwnd, path) => {
                            preferred = Some(target);
                        }
                        Destination::Remote(remote) => {
                            if let Some(remote) = self.verify_remote_transfer_folder(remote) {
                                return Some(Destination::Remote(remote));
                            }
                            preferred = Some(target);
                        }
                        destination => return Some(destination),
                    }
                }
                Target::TypeTransferFolder => {
                    if let Some(path) = self.type_transfer_folder(self.hwnd, panel_index) {
                        return Some(Destination::Folder(path));
                    }
                    preferred = Some(target);
                }
                Target::ClearTransferHistory => {
                    preferred = Some(target);
                    if confirm_yes_no(
                        self.hwnd,
                        "Wyczyść historię celów transferów",
                        "Wyczyścić ostatnie cele i ich częstotliwość użycia?".into(),
                        &self.nvda,
                    ) {
                        let previous = std::mem::take(&mut self.settings.recent_transfer_destinations);
                        if let Err(error) = self.save_settings() {
                            self.settings.recent_transfer_destinations = previous;
                            self.report_error(error);
                        } else {
                            preferred = None;
                            self.notify_in_next_window("Wyczyszczono historię celów transferów");
                        }
                    }
                }
                _ => return None,
            }
        }
    }

    fn add_regular_transfer_folders(
        &self,
        other: usize,
        mut add_folder: impl FnMut(String, String, Destination),
    ) {
        let mut seen: Vec<SavedTransferFolder> = Vec::new();
        if command_context::writable_directory(&self.panels[other].location) {
            if let Some(path) = self.panels[other].current_dir() {
                add_folder(display_name(path), path.display().to_string(), Destination::Panel(other));
                seen.push(SavedTransferFolder::Local { path: path.to_owned() });
            } else if let PanelLocation::Remote(remote) = &self.panels[other].location {
                add_folder(remote_folder_name(remote), remote_transfer_label(remote), Destination::Panel(other));
                seen.extend(SavedTransferFolder::from_remote(remote));
            }
        }
        let favorites = &self.settings.favorites;
        for path in &favorites.directories {
            let folder = SavedTransferFolder::Local { path: path.clone() };
            if seen.iter().any(|item| item.same_folder(&folder)) {
                continue;
            }
            let favorite =
                favorites::Favorite::local(favorites::FavoriteKind::Folder, path.clone());
            add_folder(
                favorites.label(&favorite),
                path.display().to_string(),
                Destination::Folder(path.clone()),
            );
            seen.push(folder);
        }
        for (favorite, profile_id) in favorites.remote_folders() {
            let folder = SavedTransferFolder::Remote {
                profile_id: profile_id.to_owned(),
                path: favorite.path.clone(),
            };
            if seen.iter().any(|item| item.same_folder(&folder)) {
                continue;
            }
            if let Some((destination, _, address)) = self.resolve_transfer_folder(&folder) {
                add_folder(favorites.label(favorite), address, destination);
                seen.push(folder);
            }
        }
        for entry in &self.settings.recent_transfer_destinations {
            let folder = &entry.folder;
            if seen.iter().any(|item| item.same_folder(folder)) {
                continue;
            }
            if let Some((destination, label, address)) = self.resolve_transfer_folder(folder) {
                add_folder(label, address, destination);
                seen.push(folder.clone());
            }
        }
    }

    fn resolve_transfer_folder(&self, folder: &SavedTransferFolder) -> Option<(Destination, String, String)> {
        match folder {
            SavedTransferFolder::Local { path } => {
                Some((Destination::Folder(path.clone()), display_name(path), path.display().to_string()))
            }
            SavedTransferFolder::Remote { profile_id, path } => {
                let mut remote = self.saved_remote_profile(profile_id)?.as_remote_location()?;
                if !command_context::writable_remote_directory(&remote) {
                    return None;
                }
                remote.path = path.clone();
                let label = remote_folder_name(&remote);
                let address = remote_transfer_label(&remote);
                let matching_panel = [1 - self.active_panel, self.active_panel].into_iter().find(|&index| {
                    matches!(&self.panels[index].location, PanelLocation::Remote(current)
                        if current.original_resource.profile_id == *profile_id && current.path == *path)
                });
                let destination = matching_panel.map_or_else(
                    || Destination::Remote(Box::new(remote)),
                    Destination::Panel,
                );
                Some((destination, label, address))
            }
        }
    }

    unsafe fn verify_remote_transfer_folder(&mut self, mut remote: Box<RemoteLocation>) -> Option<Box<RemoteLocation>> {
        loop {
            let candidate = remote.as_ref().clone();
            let detail = remote_transfer_label(&remote);
            match run_read_only_worker(
                self.hwnd,
                "Sprawdzanie folderu docelowego",
                vec![detail.clone()],
                &self.nvda,
                move |_| remote_folder_exists(&candidate),
            ) {
                Ok(Some(Ok(true))) => return Some(remote),
                Ok(Some(Ok(false))) => {
                    show_info_prompt(self.hwnd, FOLDER_UNAVAILABLE, vec![detail], Some(&self.nvda));
                    return None;
                }
                Ok(Some(Err(error))) => {
                    if let Some(retry) = self.next_sftp_retry_remote(&remote, &error.to_string()) {
                        remote = Box::new(retry);
                        continue;
                    }
                    show_info_prompt(self.hwnd, FOLDER_UNAVAILABLE, vec![detail, error.to_string()], Some(&self.nvda));
                    return None;
                }
                Ok(None) => return None,
                Err(error) => {
                    self.report_error(error);
                    return None;
                }
            }
        }
    }

    pub(super) unsafe fn type_transfer_folder(&mut self, owner: HWND, panel_index: usize) -> Option<PathBuf> {
        let current = self.panels[panel_index].current_dir_owned();
        let mut initial = self.panels[1 - panel_index]
            .current_dir()
            .map(|path| path.to_string_lossy().into_owned())
            .unwrap_or_default();
        loop {
            let input = show_input_dialog(
                owner,
                "Folder docelowy",
                "Ścieżka folderu docelowego",
                &initial,
                Some(&self.nvda),
            )?;
            match panel_navigation::typed_path(&input, current.as_deref()) {
                Ok(path) if self.verify_transfer_folder(owner, &path) => return Some(path),
                Ok(_) => {}
                Err(error) => self.report_error_for(owner, error),
            }
            initial = input;
        }
    }

    unsafe fn verify_transfer_folder(&mut self, owner: HWND, path: &Path) -> bool {
        let folder = path.to_owned();
        match run_read_only_worker(
            owner,
            "Sprawdzanie folderu docelowego",
            vec![path.display().to_string()],
            &self.nvda,
            move |_| folder.is_dir(),
        ) {
            Ok(Some(true)) => true,
            Ok(Some(false)) => {
                show_info_prompt(
                    owner,
                    FOLDER_UNAVAILABLE,
                    vec![path.display().to_string()],
                    Some(&self.nvda),
                );
                false
            }
            Ok(None) => false,
            Err(error) => {
                self.report_error_for(owner, error);
                false
            }
        }
    }

    pub(super) unsafe fn transfer_selection_to_folder(
        &mut self,
        panel_index: usize,
        move_mode: bool,
    ) {
        let targets = match self.recursive_targets(panel_index) {
            Ok(targets) => targets,
            Err(error) => {
                self.notify(error);
                return;
            }
        };
        let Some(destination) = self.choose_transfer_destination(panel_index, move_mode) else {
            return;
        };
        self.transfer_targets(
            Some(panel_index),
            destination,
            self.remote_location_for_panel(panel_index),
            targets,
            move_mode,
            false,
        );
    }

    pub(super) fn remember_transfer_directory(&mut self, directory: &Path, remote: Option<&RemoteLocation>) {
        let folder = match remote {
            Some(remote) => {
                let Some(folder) = SavedTransferFolder::from_remote(remote)
                    .filter(|_| self.saved_remote_profile(&remote.original_resource.profile_id).is_some())
                else {
                    return;
                };
                folder
            }
            None => SavedTransferFolder::Local { path: directory.to_owned() },
        };
        let previous = self.settings.recent_transfer_destinations.clone();
        add_to_history(&mut self.settings.recent_transfer_destinations, folder);
        if let Err(error) = self.save_settings() {
            self.settings.recent_transfer_destinations = previous;
            self.report_error(format!("Nie zapisano folderu w ostatnich celach. {error}"));
        }
    }

    pub(super) fn panel_showing_transfer_folder(&self, path: &Path) -> Option<usize> {
        [1 - self.active_panel, self.active_panel]
            .into_iter()
            .find(|&index| {
                self.panels[index]
                    .current_dir()
                    .is_some_and(|directory| same_path(directory, path))
            })
    }
}

fn remote_transfer_label(remote: &RemoteLocation) -> String {
    format!("{}{}", remote.original_resource.effective_display_name(), remote_display_suffix(&remote.path))
}

fn remote_folder_name(remote: &RemoteLocation) -> String {
    remote.path.file_name().map_or_else(
        || remote.original_resource.effective_display_name(),
        |name| name.to_string_lossy().into_owned(),
    )
}

fn remote_folder_exists(remote: &RemoteLocation) -> io::Result<bool> {
    if remote.uses_sftp_sudo() {
        return stat_sftp_path_via_sudo(remote, &remote.path).map(|(kind, _)| kind == SudoItemKind::Directory);
    }
    let mut client = connect_remote_client(&remote.resource)?;
    let result = client.stat(&remote.path).map(|entry| entry.is_dir());
    client.disconnect();
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn history_is_ordered_deduplicated_and_bounded() {
        let local = |path: &str| SavedTransferFolder::Local { path: PathBuf::from(path) };
        let mut history = Vec::new();
        add_to_history(&mut history, local(r"D:\Praca"));
        add_to_history(&mut history, local(r"D:\Zażółć"));
        add_to_history(&mut history, local(r"d:\praca"));
        add_to_history(&mut history, local(r"D:\Praca"));
        assert_eq!(history.len(), 2);
        assert_eq!(history[0].successful_transfers, 3);
        for index in 0..=HISTORY_LIMIT {
            add_to_history(&mut history, local(&format!(r"D:\Cel{index}")));
        }
        assert_eq!(history.len(), HISTORY_LIMIT);
        assert_eq!(history[0].folder, local(&format!(r"D:\Cel{HISTORY_LIMIT}")));
    }

    #[test]
    fn transfers_into_the_same_folder_are_refused_before_any_question() {
        let files = [PathBuf::from(r"D:\Dokumenty\plan.docx"), PathBuf::from(r"D:\Dokumenty\Rok\raport.docx")];
        let refusal = |files: &[PathBuf], folder: &str, panels| same_folder(files, None, Path::new(folder), None, panels);
        assert!(refusal(&files[..1], r"d:\dokumenty", true).unwrap().starts_with("W obu panelach"));
        assert_eq!(refusal(&files, r"D:\Dokumenty", true), Some("Źródło i cel są takie same"));
        assert_eq!(refusal(&files[..1], r"D:\Dokumenty", false), Some("Źródło i cel są takie same"));
        assert_eq!(refusal(&files, r"D:\Kopie", true), None);
    }

    #[test]
    fn folder_captions_only_add_paths_when_names_collide() {
        let mut rows = [
            Entry { label: "Projekty".into(), search_name: Some(r"D:\Praca\Projekty".into()), target: Target::Choice(0) },
            Entry { label: "Dane geograficzne".into(), search_name: Some(r"D:\Dane geograficzne".into()), target: Target::Choice(1) },
            Entry { label: "projekty".into(), search_name: Some(r"D:\Dom\Projekty".into()), target: Target::Choice(2) },
        ];
        distinguish_folder_names(&mut rows);
        assert_eq!(rows.map(|row| row.label), [
            r"Projekty, D:\Praca\Projekty", "Dane geograficzne", r"projekty, D:\Dom\Projekty",
        ]);
    }

    #[test]
    fn frequent_folders_rank_successes_then_recency_and_skip_unknown_counts() {
        let legacy = serde_json::json!({"recent_transfer_folders": [r"D:\Starszy cel"]});
        let mut settings = serde_json::from_value::<PersistedAppSettings>(legacy).unwrap().into_runtime();
        let local = |path: &str| SavedTransferFolder::Local { path: PathBuf::from(path) };
        let history = &mut settings.recent_transfer_destinations;
        assert!(ranked_transfer_uses(history).is_empty());
        let first = local(r"D:\Pierwszy");
        let second = local(r"D:\Drugi");
        let third = local(r"D:\Trzeci");
        for folder in [&first, &first, &second, &third] {
            add_to_history(history, folder.clone());
        }
        let ranked = ranked_transfer_uses(history);
        assert_eq!(ranked.iter().map(|entry| &entry.folder).collect::<Vec<_>>(), vec![&first, &third, &second]);
        let persisted = serde_json::to_value(persist_app_settings(&settings).unwrap()).unwrap();
        assert_eq!(persisted["recent_transfer_destinations"][2]["successful_transfers"], 2);
        let reopened = serde_json::from_value::<PersistedAppSettings>(persisted).unwrap().into_runtime();
        assert_eq!(reopened.recent_transfer_destinations, settings.recent_transfer_destinations);
    }

    #[test]
    fn remote_history_keeps_profile_identity_and_legacy_local_paths() {
        let legacy = serde_json::json!({"recent_transfer_folders": [r"D:\Pierwszy cel"]});
        let mut settings = serde_json::from_value::<PersistedAppSettings>(legacy).unwrap().into_runtime();
        let history = &mut settings.recent_transfer_destinations;
        let remote = |profile: &str, path: &str| SavedTransferFolder::Remote {
            profile_id: profile.into(),
            path: PathBuf::from(path),
        };
        let first = remote("webdav-1", "/Żółć %20");
        let second = remote("webdav-2", "/Żółć %20");
        add_to_history(history, first.clone());
        add_to_history(history, second.clone());
        add_to_history(history, first.clone());
        assert_eq!((&history[0].folder, history[0].successful_transfers), (&first, 2));
        assert_eq!((&history[1].folder, history[1].successful_transfers), (&second, 1));
        let persisted = serde_json::to_value(persist_app_settings(&settings).unwrap()).unwrap();
        assert_eq!(persisted["recent_transfer_folders"], serde_json::json!([r"D:\Pierwszy cel"]));
        assert_eq!(persisted["recent_transfer_destinations"][0]["path"], "/Żółć %20");
        assert_eq!(
            serde_json::from_value::<PersistedAppSettings>(persisted).unwrap().into_runtime().recent_transfer_destinations,
            settings.recent_transfer_destinations,
        );
    }

    #[test]
    fn a_pending_folder_check_can_be_canceled_without_waiting_for_the_file_system() {
        let (_pending, available) = mpsc::channel::<bool>();
        assert_eq!(wait_for_read_only_work(available, &AtomicBool::new(true)).unwrap(), None);
    }
}

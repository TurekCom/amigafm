use super::*;
use command_picker::{Entry, FavoriteEdit, Target};
use shortcut_bindings::Bindings;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_OEM_MINUS, VK_OEM_PLUS};

pub(super) const SLOT_ORDER: [u8; 12] = [1, 2, 3, 4, 5, 6, 7, 8, 9, 0, 10, 11];

pub(super) fn slot_key(slot: u8) -> u16 {
    match slot {
        10 => VK_OEM_MINUS,
        11 => VK_OEM_PLUS,
        digit => u16::from(b'0' + digit),
    }
}

pub(super) fn slot_label(slot: u8) -> &'static str {
    ["0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "minus", "równa się"]
        .get(usize::from(slot)).copied().unwrap_or("")
}

#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub(super) enum FavoriteKind {
    Folder,
    File,
}

impl FavoriteKind {
    fn label(self) -> &'static str {
        match self {
            Self::Folder => "folder",
            Self::File => "plik",
        }
    }
}

#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(super) enum FavoriteView {
    #[default]
    All,
    Folders,
    Files,
}

impl FavoriteView {
    pub(super) const OPTIONS: [Self; 3] = [Self::All, Self::Folders, Self::Files];

    pub(super) fn button_label(self) -> &'static str {
        match self {
            Self::All => "&Wszystkie",
            Self::Folders => "&Foldery",
            Self::Files => "&Pliki",
        }
    }

    pub(super) fn includes(self, kind: FavoriteKind) -> bool {
        match self {
            Self::All => true,
            Self::Folders => kind == FavoriteKind::Folder,
            Self::Files => kind == FavoriteKind::File,
        }
    }
}

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) enum FavoriteAction {
    Manage,
    Rename,
    Remove,
    CopyPath,
}

impl FavoriteAction {
    pub(super) const DIRECT: [Self; 3] = [Self::Rename, Self::Remove, Self::CopyPath];

    fn panel_action(self) -> Option<PanelAction> {
        match self {
            Self::Manage => None,
            Self::Rename => Some(PanelAction::Rename),
            Self::Remove => Some(PanelAction::Delete),
            Self::CopyPath => Some(PanelAction::CopyPath),
        }
    }

    pub(super) fn from_panel_action(action: PanelAction) -> Option<Self> {
        if action == PanelAction::ToggleFavorite {
            Some(Self::Remove)
        } else {
            Self::DIRECT.into_iter().find(|candidate| candidate.panel_action() == Some(action))
        }
    }

    pub(super) fn is_available(self, favorite: &Favorite) -> bool {
        self != Self::CopyPath || (favorite.profile_id.is_none() && favorite.path.is_absolute())
    }

    pub(super) fn label(self) -> &'static str {
        match self {
            Self::Manage => "Zarządzaj…",
            Self::Rename => "Zmień nazwę wpisu…",
            Self::Remove => "Usuń wpis z ulubionych",
            Self::CopyPath => "Kopiuj ścieżkę",
        }
    }

    pub(super) fn help_label(self, bindings: &shortcut_bindings::Bindings) -> String {
        let shortcut = self.panel_action().into_iter()
            .chain((self == Self::Remove).then_some(PanelAction::ToggleFavorite))
            .map(|action| bindings.labels(action)).filter(|keys| !keys.is_empty())
            .collect::<Vec<_>>().join(", ");
        if shortcut.is_empty() {
            self.label().to_string()
        } else {
            format!("{shortcut} – {}", self.label())
        }
    }
}

#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub(super) struct Favorite {
    pub kind: FavoriteKind,
    pub path: PathBuf,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    profile_id: Option<String>,
}

impl Favorite {
    pub fn local(kind: FavoriteKind, path: PathBuf) -> Self {
        Self {
            kind,
            path,
            profile_id: None,
        }
    }

    pub fn from_path(path: PathBuf) -> io::Result<Self> {
        if !path.is_absolute() {
            return Err(io::Error::other("Podaj pełną ścieżkę do pliku lub folderu"));
        }
        let metadata = fs::metadata(&path)?;
        let kind = if metadata.is_dir() {
            FavoriteKind::Folder
        } else if metadata.is_file() {
            FavoriteKind::File
        } else {
            return Err(io::Error::other("Wybierz plik lub folder"));
        };
        Ok(Self::local(kind, path))
    }

    fn location_hint(&self) -> String {
        use std::path::{Component, Prefix};

        let Some(parent) = self.path.parent() else {
            return String::new();
        };
        let mut parts = Vec::new();
        if let Some(folder) = parent.file_name() {
            parts.push(format!("folder {}", folder.to_string_lossy()));
        }
        if let Some(Component::Prefix(prefix)) = parent.components().next() {
            match prefix.kind() {
                Prefix::Disk(letter) | Prefix::VerbatimDisk(letter) => {
                    parts.push(format!("dysk {}", char::from(letter)));
                }
                Prefix::UNC(_, share) | Prefix::VerbatimUNC(_, share) => {
                    parts.push(format!("udział {}", share.to_string_lossy()));
                }
                _ => {}
            }
        }
        parts.join(", ")
    }
}

fn append_context_for_equal_labels(labels: &mut [String], context: impl Fn(usize) -> String) {
    let mut counts = HashMap::new();
    for label in labels.iter() {
        *counts.entry(label.to_lowercase()).or_insert(0usize) += 1;
    }
    for (index, label) in labels.iter_mut().enumerate() {
        if counts[&label.to_lowercase()] > 1 {
            let extra = context(index);
            if !extra.is_empty() {
                label.push_str(", ");
                label.push_str(&extra);
            }
        }
    }
}

#[derive(Clone, Debug, Serialize, Deserialize)]
struct Alias {
    favorite: Favorite,
    label: String,
}

#[derive(Clone, Default, Serialize, Deserialize)]
#[serde(default)]
pub(super) struct FavoriteOptions {
    shortcuts: [Option<Favorite>; 10],
    #[serde(skip_serializing_if = "FavoriteOptions::extra_slots_empty")]
    extra_shortcuts: [Option<Favorite>; 2],
    aliases: Vec<Alias>,
    remote: Vec<Favorite>,
    pub open_file_on_shortcut: bool,
}

impl FavoriteOptions {
    fn extra_slots_empty(slots: &[Option<Favorite>; 2]) -> bool {
        slots.iter().all(Option::is_none)
    }

    pub(super) fn map_webdav_paths(
        &mut self,
        resources: &[NetworkResource],
        map: impl Fn(&NetworkResource, &Path) -> PathBuf,
    ) {
        for favorite in self.remote.iter_mut()
            .chain(self.shortcuts.iter_mut().chain(&mut self.extra_shortcuts).flatten())
            .chain(self.aliases.iter_mut().map(|alias| &mut alias.favorite))
        {
            if let Some(resource) = resources.iter().find(|resource| {
                resource.protocol == NetworkProtocol::WebDav
                    && favorite.profile_id.as_deref() == Some(resource.profile_id.as_str())
            }) {
                favorite.path = map(resource, &favorite.path);
            }
        }
    }
}

#[derive(Clone, Default)]
pub(super) struct Favorites {
    pub directories: Vec<PathBuf>,
    pub files: Vec<PathBuf>,
    pub options: FavoriteOptions,
}

struct FavoriteDetails {
    slot: Option<u8>,
    alias: Option<String>,
}

struct MergedFavorite {
    source: Favorite,
    destination: Favorite,
    source_details: FavoriteDetails,
    destination_details: FavoriteDetails,
    merged_details: FavoriteDetails,
}

pub(super) struct FavoriteMoveCollision {
    from: PathBuf,
    to: PathBuf,
    existing: Vec<Favorite>,
    merged: Vec<MergedFavorite>,
}

impl Favorites {
    pub(super) fn remote_folders(&self) -> impl Iterator<Item = (&Favorite, &str)> {
        self.options.remote.iter()
            .filter(|favorite| favorite.kind == FavoriteKind::Folder)
            .filter_map(|favorite| Some((favorite, favorite.profile_id.as_deref()?)))
    }

    fn paths_mut(&mut self, kind: FavoriteKind) -> &mut Vec<PathBuf> {
        match kind {
            FavoriteKind::Folder => &mut self.directories,
            FavoriteKind::File => &mut self.files,
        }
    }

    fn add(&mut self, favorite: &Favorite) -> bool {
        if favorite.profile_id.is_some() {
            if self.options.remote.contains(favorite) {
                return false;
            }
            self.options.remote.push(favorite.clone());
            return true;
        }
        let list = self.paths_mut(favorite.kind);
        if list.contains(&favorite.path) {
            return false;
        }
        list.push(favorite.path.clone());
        list.sort_by_cached_key(|path| name_order::name_key(&path.to_string_lossy()));
        true
    }

    fn toggle(&mut self, favorite: &Favorite) -> bool {
        if self.add(favorite) {
            true
        } else {
            self.remove(favorite);
            false
        }
    }

    fn entries(&self) -> impl Iterator<Item = Favorite> + '_ {
        self.directories
            .iter()
            .map(|path| Favorite::local(FavoriteKind::Folder, path.clone()))
            .chain(
                self.files
                    .iter()
                    .map(|path| Favorite::local(FavoriteKind::File, path.clone())),
            )
            .chain(self.options.remote.iter().cloned())
    }

    pub fn assigned_to(&self, slot: u8) -> Option<&Favorite> {
        self.options.shortcuts.iter().chain(&self.options.extra_shortcuts)
            .nth(usize::from(slot))?.as_ref()
    }

    fn slot_for(&self, favorite: &Favorite) -> Option<u8> {
        self.options.shortcuts.iter().chain(&self.options.extra_shortcuts)
            .position(|entry| entry.as_ref() == Some(favorite))
            .map(|index| index as u8)
    }

    fn picker_entries(
        &self,
        favorites: &[Favorite],
        descriptions: &[String],
        bindings: &Bindings,
    ) -> Vec<Entry> {
        let mut slots = SLOT_ORDER.map(|_| None);
        let mut unassigned = Vec::new();
        for (index, (favorite, description)) in favorites.iter().zip(descriptions).enumerate() {
            let mut row = Entry {
                search_name: Some(display_name(&favorite.path)),
                target: Target::Favorite {
                    index,
                    kind: favorite.kind,
                    action: None,
                },
                label: description.clone(),
            };
            if let Some(slot) = self.slot_for(favorite)
                && let Some(position) = SLOT_ORDER.iter().position(|&key| key == slot)
            {
                let action = PanelAction::FavoriteSlot(slot);
                let keys = bindings.chords(action);
                if keys == [shortcut_bindings::KeyChord::new(slot_key(slot), Modifiers::CONTROL_SHIFT)] {
                    row.label.push_str(&format!(", {}", slot_label(slot)));
                } else if !keys.is_empty() {
                    row.label.push_str(&format!(", skrót {}", bindings.labels(action)));
                }
                slots[position] = Some(row);
            } else {
                unassigned.push(row);
            }
        }
        unassigned.sort_by_cached_key(|entry| name_order::name_key(&entry.label));
        slots.into_iter().flatten().chain(unassigned).collect()
    }

    fn set_slot(&mut self, slot: u8, favorite: &Favorite) {
        if let Some(entry) = self.options.shortcuts.iter_mut().chain(&mut self.options.extra_shortcuts)
            .nth(usize::from(slot))
        {
            *entry = Some(favorite.clone());
        }
    }

    fn unassign(&mut self, favorite: &Favorite) {
        for entry in self.options.shortcuts.iter_mut().chain(&mut self.options.extra_shortcuts) {
            if entry.as_ref() == Some(favorite) {
                *entry = None;
            }
        }
    }

    fn assign(&mut self, slot: u8, favorite: &Favorite) {
        self.add(favorite);
        self.unassign(favorite);
        self.set_slot(slot, favorite);
    }

    pub fn label(&self, favorite: &Favorite) -> String {
        self.options
            .aliases
            .iter()
            .find(|alias| alias.favorite == *favorite)
            .map(|alias| alias.label.clone())
            .unwrap_or_else(|| display_name(&favorite.path))
    }

    fn name(&mut self, favorite: &Favorite, label: &str) {
        self.options
            .aliases
            .retain(|alias| alias.favorite != *favorite);
        if !label.is_empty() {
            self.options.aliases.push(Alias {
                favorite: favorite.clone(),
                label: label.to_string(),
            });
        }
    }

    fn remove(&mut self, favorite: &Favorite) {
        self.remove_path(favorite);
        self.options
            .aliases
            .retain(|alias| alias.favorite != *favorite);
        self.unassign(favorite);
    }

    fn relocate(&mut self, old: &Favorite, new: &Favorite) {
        self.remove_path(old);
        self.add(new);
        if let Some(slot) = self.slot_for(old) {
            self.unassign(new);
            self.set_slot(slot, new);
        }
        if let Some(index) = self
            .options
            .aliases
            .iter()
            .position(|alias| alias.favorite == *old)
        {
            let label = self.options.aliases.remove(index).label;
            self.name(new, &label);
        }
    }

    fn details(&self, favorite: &Favorite) -> FavoriteDetails {
        FavoriteDetails {
            slot: self.slot_for(favorite),
            alias: self.options.aliases.iter().find(|alias| alias.favorite == *favorite)
                .map(|alias| alias.label.clone()),
        }
    }

    fn restore(&mut self, favorite: &Favorite, details: FavoriteDetails) {
        if !self.add(favorite) { return; }
        if let Some(slot) = details.slot.filter(|&slot| self.assigned_to(slot).is_none()) {
            self.set_slot(slot, favorite);
        }
        if let Some(alias) = details.alias {
            self.name(favorite, &alias);
        }
    }

    fn local_relocations(&self, from: &Path, to: &Path) -> Vec<(Favorite, Favorite)> {
        self.entries().filter(|favorite| favorite.profile_id.is_none()).filter_map(|favorite| {
            let path = file_undo::relocated_path(&favorite.path, from, to)?;
            let destination = Favorite::local(favorite.kind, path);
            Some((favorite, destination))
        }).collect()
    }

    pub(super) fn follow_local_move(&mut self, from: &Path, to: &Path) -> (bool, Option<FavoriteMoveCollision>) {
        let existing: Vec<_> = self.entries().filter(|favorite| favorite.profile_id.is_none()
            && favorite.path.starts_with(to) && !favorite.path.starts_with(from)).collect();
        let relocations = self.local_relocations(from, to);
        let changed = !relocations.is_empty();
        let mut merged = Vec::new();
        for (source, destination) in relocations {
            if existing.contains(&destination) {
                let source_details = self.details(&source);
                let destination_details = self.details(&destination);
                self.relocate(&source, &destination);
                let merged_details = self.details(&destination);
                merged.push(MergedFavorite { source, destination, source_details, destination_details, merged_details });
            } else {
                self.relocate(&source, &destination);
            }
        }
        let collision = (!existing.is_empty()).then(|| FavoriteMoveCollision {
            from: from.to_owned(), to: to.to_owned(), existing, merged,
        });
        (changed, collision)
    }

    pub(super) fn retarget_after_undo(&mut self, changes: &file_undo::Changes, collisions: &mut Vec<FavoriteMoveCollision>) -> bool {
        let mut changed = false;
        for change in changes.iter() {
            let file_undo::PathChange::Moved { from, to } = change else { continue; };
            let collision = collisions.iter().rposition(|collision| collision.from == *to && collision.to == *from)
                .map(|index| collisions.remove(index));
            for (source, destination) in self.local_relocations(from, to) {
                if collision.as_ref().is_some_and(|collision| collision.existing.contains(&source)) {
                    continue;
                }
                self.relocate(&source, &destination);
                changed = true;
            }
            if let Some(collision) = collision {
                for merge in collision.merged {
                    if !self.entries().any(|entry| entry == merge.destination) { continue; }
                    let current = self.details(&merge.destination);
                    let mut source_details = merge.source_details;
                    if current.slot != merge.merged_details.slot {
                        source_details.slot = current.slot;
                    }
                    if current.alias != merge.merged_details.alias {
                        source_details.alias = current.alias;
                    }
                    self.remove(&merge.destination);
                    self.restore(&merge.source, source_details);
                    self.restore(&merge.destination, merge.destination_details);
                    changed = true;
                }
            }
        }
        changed
    }

    fn remove_path(&mut self, favorite: &Favorite) {
        if favorite.profile_id.is_some() {
            self.options.remote.retain(|entry| entry != favorite);
        } else {
            self.paths_mut(favorite.kind)
                .retain(|path| *path != favorite.path);
        }
    }
}

impl AppSettings {
    pub(super) fn migrate_network_profile_ids(&mut self) {
        for resource in &mut self.network_resources {
            resource.ensure_profile_id();
        }
        let profiles = &self.network_resources;
        for location in [
            &mut self.left_panel_location,
            &mut self.right_panel_location,
        ] {
            let Some(PanelLocation::Remote(remote)) = location else {
                continue;
            };
            if !remote.original_resource.profile_id.is_empty() {
                continue;
            }
            let original = &remote.original_resource;
            let mut matching = profiles.iter().filter(|profile| {
                profile.stable_key() == original.stable_key()
                    && profile.username == original.username
                    && profile.anonymous == original.anonymous
            });
            if let Some(profile) = matching.next()
                && matching.next().is_none()
            {
                remote
                    .original_resource
                    .profile_id
                    .clone_from(&profile.profile_id);
                remote.resource.profile_id.clone_from(&profile.profile_id);
            }
        }
    }
}

impl AppState {
    fn favorite_descriptions(&self, list: &[&Favorite]) -> Vec<String> {
        let mut labels: Vec<_> = list
            .iter()
            .map(|favorite| {
                let mut label = self.settings.favorites.label(favorite);
                if let Some(profile_id) = &favorite.profile_id {
                    if let Some(profile) = self.saved_remote_profile(profile_id) {
                        label.push_str(&format!(", połączenie {}", profile.effective_display_name()));
                    } else {
                        label.push_str(", niedostępne połączenie");
                    }
                }
                label
            })
            .collect();
        append_context_for_equal_labels(&mut labels, |index| list[index].kind.label().into());
        append_context_for_equal_labels(&mut labels, |index| list[index].location_hint());
        append_context_for_equal_labels(&mut labels, |index| {
            format!("ścieżka {}", list[index].path.display())
        });
        labels
    }

    fn save_favorites(&mut self, change: impl FnOnce(&mut Favorites)) -> bool {
        self.save_favorites_from(self.hwnd, change)
    }

    fn save_favorites_from(&mut self, owner: HWND, change: impl FnOnce(&mut Favorites)) -> bool {
        let prior = self.settings.favorites.clone();
        change(&mut self.settings.favorites);
        if let Err(error) = self.save_settings() {
            self.settings.favorites = prior;
            self.report_error_for(owner, format!("Nie zapisano ulubionych. {error}"));
            return false;
        }
        unsafe {
            self.refresh_favorite_panels();
        }
        true
    }

    pub(super) fn can_add_favorite(&self, panel_index: usize) -> bool {
        if let Some(remote) = self.remote_location_for_panel(panel_index) {
            return self
                .saved_remote_profile(&remote.original_resource.profile_id)
                .is_some()
                && self.panels[panel_index]
                    .selected_entry()
                    .is_some_and(|entry| {
                        matches!(entry.kind, EntryKind::File | EntryKind::Directory)
                            && entry.path.is_some()
                    });
        }
        matches!(
            self.panels[panel_index].location,
            PanelLocation::Filesystem(_)
                | PanelLocation::FavoriteDirectories
                | PanelLocation::FavoriteFiles
                | PanelLocation::Drives
        ) && self.panels[panel_index]
            .selected_entry()
            .is_some_and(|entry| {
                matches!(
                    entry.kind,
                    EntryKind::File | EntryKind::Directory | EntryKind::Drive
                ) && entry.path.as_deref().is_some_and(Path::is_absolute)
            })
    }

    // A sleeping disk or an unreachable share can take seconds to answer.
    // None means that the user stopped waiting.
    unsafe fn check_local_favorite(&self, path: PathBuf) -> io::Result<Option<Favorite>> {
        let line = path.display().to_string();
        run_read_only_worker(self.hwnd, "Sprawdzanie ścieżki", vec![line], &self.nvda, move |_| {
            Favorite::from_path(path)
        })?
        .transpose()
    }

    unsafe fn favorite_under_cursor(&self, panel_index: usize) -> io::Result<Option<Favorite>> {
        if !self.can_add_favorite(panel_index) {
            return Err(io::Error::other(
                "Wskaż plik lub folder lokalny albo zapisane połączenie",
            ));
        }
        let entry = self.panels[panel_index].selected_entry().unwrap();
        self.favorite_from_entry(panel_index, entry)
    }

    unsafe fn favorite_from_entry(&self, panel_index: usize, entry: &PanelEntry) -> io::Result<Option<Favorite>> {
        let path = entry
            .path
            .clone()
            .ok_or_else(|| io::Error::other("Brak ścieżki wskazanego elementu"))?;
        if let Some(remote) = self.remote_location_for_panel(panel_index) {
            let profile_id = remote.original_resource.profile_id;
            let kind = match entry.kind {
                EntryKind::File => FavoriteKind::File,
                EntryKind::Directory => FavoriteKind::Folder,
                _ => return Err(io::Error::other("Wybierz plik lub folder z serwera")),
            };
            if self.saved_remote_profile(&profile_id).is_none() {
                return Err(io::Error::other("Najpierw zapisz połączenie sieciowe"));
            }
            return Ok(Some(Favorite {
                kind,
                path,
                profile_id: Some(profile_id),
            }));
        }
        self.check_local_favorite(path)
    }

    pub(super) fn saved_remote_profile(&self, id: &str) -> Option<&NetworkResource> {
        (!id.is_empty()).then_some(())?;
        self.settings
            .network_resources
            .iter()
            .find(|resource| resource.profile_id == id)
    }

    pub(super) fn favorite_profile_available(&self, favorite: &Favorite) -> bool {
        favorite.profile_id.as_ref().is_none_or(|id| {
            self.saved_remote_profile(id)
                .and_then(NetworkResource::as_remote_location)
                .is_some()
        })
    }

    pub(super) fn can_favorite_current_folder(&self, panel_index: usize) -> bool {
        self.panels[panel_index].current_dir().is_some()
            || self
                .remote_location_for_panel(panel_index)
                .is_some_and(|remote| {
                    self.saved_remote_profile(&remote.original_resource.profile_id)
                        .is_some()
                })
    }

    pub(super) unsafe fn add_panel_selection_to_favorites(&mut self, panel_index: usize) {
        let paths = match self.current_targets(panel_index) {
            Ok(paths) => paths,
            Err(error) => {
                self.notify(error);
                return;
            }
        };
        let entries: Vec<_> = if self.remote_location_for_panel(panel_index).is_some() {
            self.panels[panel_index]
                .visible_entries()
                .filter(|entry| entry.path.as_ref().is_some_and(|path| paths.contains(path)))
                .filter_map(|entry| self.favorite_from_entry(panel_index, entry).ok().flatten())
                .collect()
        } else {
            match run_read_only_worker(
                self.hwnd, "Sprawdzanie dostępności plików", Vec::new(), &self.nvda, move |canceled| {
                    paths
                        .into_iter()
                        .take_while(|_| !canceled.load(Ordering::Relaxed))
                        .filter_map(|path| Favorite::from_path(path).ok())
                        .collect()
                },
            ) {
                Ok(Some(entries)) => entries,
                Ok(None) => return,
                Err(error) => return self.report_error(error),
            }
        };
        self.add_favorites(entries);
    }

    pub(super) unsafe fn toggle_favorite_under_cursor(&mut self, panel_index: usize) {
        let favorite = match self.favorite_under_cursor(panel_index) {
            Ok(Some(favorite)) => favorite,
            Ok(None) => return,
            Err(error) => return self.report_error(error),
        };
        let mut added = false;
        if self.save_favorites(|favorites| added = favorites.toggle(&favorite)) {
            self.notify(if added { "Dodano do ulubionych" } else { "Usunięto wpis z ulubionych" });
        }
    }

    pub(super) fn add_current_folder_to_favorites(&mut self, panel_index: usize) {
        if let Some(path) = self.panels[panel_index].current_dir_owned() {
            self.add_favorites([Favorite::local(FavoriteKind::Folder, path)]);
        } else if let Some(remote) = self.remote_location_for_panel(panel_index)
            && self
                .saved_remote_profile(&remote.original_resource.profile_id)
                .is_some()
        {
            self.add_favorites([Favorite {
                kind: FavoriteKind::Folder,
                path: remote.path,
                profile_id: Some(remote.original_resource.profile_id),
            }]);
        } else {
            self.notify("Otwórz lokalny folder");
        }
    }

    pub(super) fn add_favorites(&mut self, entries: impl IntoIterator<Item = Favorite>) {
        let mut next = self.settings.favorites.clone();
        let count = entries
            .into_iter()
            .filter(|favorite| next.add(favorite))
            .count();
        if count == 0 {
            self.notify("Brak nowych pozycji do dodania");
        } else if self.save_favorites(|favorites| *favorites = next) {
            self.notify(format!(
                "Dodano do ulubionych {}",
                pluralized_elements(count)
            ));
        }
    }

    pub(super) unsafe fn assign_favorite_under_cursor(&mut self, panel_index: usize, digit: u8) {
        match self.favorite_under_cursor(panel_index) {
            Ok(Some(favorite)) => {
                self.assign_favorite(digit, &favorite);
            }
            Ok(None) => {}
            Err(error) => self.report_error(error),
        }
    }

    unsafe fn assign_favorite(&mut self, digit: u8, favorite: &Favorite) {
        if let Some((_, announcement)) = self.assign_favorite_from(self.hwnd, digit, favorite) {
            self.notify(announcement);
        }
    }

    unsafe fn assign_favorite_from(&mut self, owner: HWND, digit: u8, favorite: &Favorite) -> Option<(bool, String)> {
        if !SLOT_ORDER.contains(&digit) {
            return None;
        }
        let label = slot_label(digit);
        let name = self.settings.favorites.label(favorite);
        if let Some(previous) = self.settings.favorites.assigned_to(digit) {
            if previous == favorite {
                return Some((false, format!("{name} ma już przypisany klawisz {label}")));
            }
            let descriptions = self.favorite_descriptions(&[previous, favorite]);
            if show_choice_prompt(
                owner,
                "Zastąp przypisanie",
                vec![
                    format!("Pod klawiszem {label} jest {}", descriptions[0]),
                    format!("Nowe przypisanie to {}", descriptions[1]),
                ],
                vec![
                    DialogButton {
                        id: ID_DIALOG_OK,
                        label: "&Zastąp",
                        is_default: false,
                    },
                    DialogButton {
                        id: ID_DIALOG_CANCEL,
                        label: "&Anuluj",
                        is_default: true,
                    },
                ],
                Some(&self.nvda),
            ) != ID_DIALOG_OK {
                return None;
            }
        }
        self.save_favorites_from(owner, |favorites| favorites.assign(digit, favorite))
            .then(|| (true, format!("Przypisano klawisz {label}. {name}")))
    }

    pub(super) unsafe fn navigate_numbered_favorite(&mut self, panel_index: usize, digit: u8) {
        if let Some(favorite) = self.settings.favorites.assigned_to(digit).cloned() {
            self.navigate_favorite(
                panel_index,
                &favorite,
                self.settings.favorites.options.open_file_on_shortcut,
            );
        } else {
            self.notify(format!("Do klawisza {} nie przypisano ulubionej pozycji", slot_label(digit)));
        }
    }

    unsafe fn navigate_favorite(
        &mut self,
        panel_index: usize,
        favorite: &Favorite,
        open_file: bool,
    ) {
        let name = self.settings.favorites.label(favorite);
        if let Some(profile_id) = &favorite.profile_id {
            let Some(mut remote) = self
                .saved_remote_profile(profile_id)
                .and_then(NetworkResource::as_remote_location)
            else {
                self.notify(format!(
                    "Ulubiona pozycja {name}. Zapisane połączenie jest niedostępne."
                ));
                return;
            };
            let selection = match favorite.kind {
                FavoriteKind::Folder => {
                    remote.path = favorite.path.clone();
                    self.open_named_location(panel_index, PanelLocation::Remote(remote), name);
                    return;
                }
                FavoriteKind::File if open_file => {
                    self.open_remote_file_in_background(remote, favorite.path.clone(), name, None);
                    return;
                }
                FavoriteKind::File => {
                    let Some(directory) = remote_parent_path(&favorite.path) else {
                        return;
                    };
                    remote.path = directory;
                    Some(panel_navigation::Position::Path(favorite.path.clone()))
                }
            };
            self.open_visit(
                panel_index,
                panel_navigation::Visit::to_location(PanelLocation::Remote(remote), selection),
            );
            return;
        }
        let current = match self.check_local_favorite(favorite.path.clone()) {
            Ok(Some(current)) => current,
            Ok(None) => return,
            Err(_) => {
                self.notify(format!(
                    "Ulubiony {} {name} jest teraz niedostępny. W razie przeniesienia zmień ścieżkę w Ulubionych.",
                    favorite.kind.label()
                ));
                return;
            }
        };
        if current.kind != favorite.kind {
            self.notify(format!(
                "Pozycja {name} zmieniła rodzaj. Wskaż jej nową lokalizację w ulubionych."
            ));
            return;
        }
        let (directory, leaf) = match favorite.kind {
            FavoriteKind::Folder => {
                self.open_named_location(
                    panel_index, PanelLocation::Filesystem(favorite.path.clone()), name,
                );
                return;
            }
            FavoriteKind::File if open_file => {
                match self.open_and_record_local_file(&favorite.path) {
                    Ok(()) => self.notify(format!("Otwieram {name}")),
                    Err(error) => self.report_error(error),
                }
                return;
            }
            FavoriteKind::File => {
                let Some(parent) = favorite.path.parent() else {
                    return;
                };
                (parent.to_path_buf(), Some(favorite.path.clone()))
            }
        };
        self.open_local_location(panel_index, directory, leaf);
    }

    pub(super) unsafe fn show_favorites(&mut self, panel_index: usize) {
        let mut last_managed = None;
        let mut position = command_picker::FavoritePosition::default();
        let mut view = FavoriteView::default();
        loop {
            let favorites = &self.settings.favorites;
            let list: Vec<_> = favorites.entries().collect();
            let descriptions = self.favorite_descriptions(&list.iter().collect::<Vec<_>>());
            let entries = favorites.picker_entries(&list, &descriptions, &self.settings.keyboard_shortcuts);
            let names: Vec<_> = list.iter().map(|favorite| favorites.label(favorite)).collect();
            let preferred = last_managed
                .as_ref()
                .and_then(|favorite| list.iter().position(|entry| entry == favorite))
                .map(|index| Target::Favorite {
                    index,
                    kind: list[index].kind,
                    action: None,
                });
            let owner = self.hwnd;
            let nvda = self.nvda.clone();
            let bindings = self.settings.keyboard_shortcuts.clone();
            let announce = self.view_options.announce_extra_actions;
            let mut removed = HashSet::new();
            let mut edit = |picker, index, operation| {
                let favorite = list.get(index)?;
                let (changed, announcement) = match operation {
                    FavoriteEdit::Assign(digit) => self.assign_favorite_from(picker, digit, favorite)?,
                    FavoriteEdit::Remove => {
                        let announcement = self.remove_favorite_from(picker, favorite)?;
                        removed.insert(index);
                        (true, announcement)
                    }
                };
                self.set_status(announcement.clone());
                let entries = changed.then(|| {
                    let mut entries = self.settings.favorites.picker_entries(&list, &descriptions, &bindings);
                    entries.retain(|entry| !matches!(entry.target, Target::Favorite { index, .. } if removed.contains(&index)));
                    entries
                });
                Some(command_picker::FavoriteUpdate { entries, announcement })
            };
            match command_picker::show_favorites(
                owner,
                view,
                &entries,
                preferred,
                &nvda,
                &bindings,
                &list,
                &names,
                &mut position,
                announce,
                &mut edit,
            ) {
                Ok(Some(Target::Favorite {
                    index, action, ..
                })) => {
                    let Some(favorite) = list.get(index) else {
                        break;
                    };
                    if let Some((selected_view, action)) = action {
                        view = selected_view;
                        self.window_speech = None;
                        last_managed = self.manage_favorite(favorite, &descriptions[index], action);
                        position.announcement = self.take_window_speech();
                    } else {
                        self.navigate_favorite(panel_index, favorite, false);
                        break;
                    }
                }
                Ok(Some(Target::FavoriteSlot(digit))) => {
                    self.navigate_numbered_favorite(panel_index, digit);
                    break;
                }
                Ok(_) => break,
                Err(error) => {
                    self.report_error(error);
                    break;
                }
            }
        }
    }

    unsafe fn manage_favorite(
        &mut self,
        favorite: &Favorite,
        description: &str,
        action: FavoriteAction,
    ) -> Option<Favorite> {
        const ASSIGN: i32 = 3601;
        const RENAME: i32 = 3602;
        const RELOCATE: i32 = 3603;
        const REMOVE: i32 = 3604;
        const EDIT: i32 = 3605;
        const COPY_PATH: i32 = 3606;
        let name = self.settings.favorites.label(favorite);
        let mut buttons = vec![
            (ASSIGN, "Skrót…"),
            (EDIT, "Edytuj…"),
            (REMOVE, "Usuń"),
        ];
        if FavoriteAction::CopyPath.is_available(favorite) {
            buttons.push((COPY_PATH, FavoriteAction::CopyPath.label()));
        }
        buttons.push((ID_DIALOG_CANCEL, "Wróć"));
        let mut choice = match action {
            FavoriteAction::Rename => RENAME,
            FavoriteAction::Remove => REMOVE,
            FavoriteAction::CopyPath => COPY_PATH,
            FavoriteAction::Manage => show_choice_prompt(
                self.hwnd,
                "Zarządzaj ulubionym",
                vec![description.to_string()],
                buttons
                    .into_iter()
                    .map(|(id, label)| DialogButton {
                        id,
                        label,
                        is_default: id == ASSIGN,
                    })
                    .collect(),
                Some(&self.nvda),
            ),
        };
        if choice == EDIT {
            choice = show_choice_prompt(
                self.hwnd,
                "Edytuj ulubione",
                vec![description.to_string()],
                [
                    (RENAME, "Nazwa…"),
                    (RELOCATE, "Ścieżka…"),
                    (ID_DIALOG_CANCEL, "Wróć"),
                ]
                .into_iter()
                .map(|(id, label)| DialogButton {
                    id,
                    label,
                    is_default: id == RENAME,
                })
                .collect(),
                Some(&self.nvda),
            );
        }
        match choice {
            COPY_PATH if FavoriteAction::CopyPath.is_available(favorite) => {
                self.copy_windows_paths(std::slice::from_ref(&favorite.path));
            }
            ASSIGN => self.choose_favorite_assignment(favorite),
            RENAME => {
                if let Some(value) = show_input_dialog(
                    self.hwnd,
                    "Nazwa ulubionego",
                    "Nowa nazwa pozycji",
                    &name,
                    Some(&self.nvda),
                ) {
                    let value = value.trim();
                    if !value.is_empty()
                        && self.save_favorites(|favorites| favorites.name(favorite, value))
                    {
                        self.notify_in_next_window("Zmieniono nazwę ulubionego");
                    }
                }
            }
            RELOCATE => {
                if let Some(value) = show_input_dialog(
                    self.hwnd,
                    "Zmień ścieżkę ulubionego",
                    "Pełna ścieżka do pliku lub folderu",
                    &favorite.path.to_string_lossy(),
                    Some(&self.nvda),
                ) {
                    let updated = if favorite.profile_id.is_some() {
                        if value.trim().starts_with('/') {
                            Ok(Some(Favorite {
                                path: normalize_remote_path_text(value.trim()),
                                ..favorite.clone()
                            }))
                        } else {
                            Err(io::Error::other(
                                "Podaj pełną ścieżkę na serwerze rozpoczynającą się od ukośnika",
                            ))
                        }
                    } else {
                        self.check_local_favorite(PathBuf::from(panel_navigation::without_quotes(&value)))
                    };
                    match updated {
                        Ok(None) => {}
                        Ok(Some(new)) if new == *favorite => {}
                        Ok(Some(new)) if self.settings.favorites.entries().any(|entry| entry == new) => {
                            self.notify_in_next_window("Ta ścieżka jest już w ulubionych");
                        }
                        Ok(Some(new)) if new.kind == favorite.kind => {
                            if self.save_favorites(|favorites| favorites.relocate(favorite, &new)) {
                                self.notify_in_next_window("Zmieniono ścieżkę ulubionego");
                                return Some(new);
                            }
                        }
                        Ok(_) => self.notify_in_next_window("Wskaż element tego samego rodzaju"),
                        Err(error) => self.report_error(error),
                    }
                }
            }
            REMOVE => {
                if let Some(message) = self.remove_favorite_from(self.hwnd, favorite) {
                    self.notify_in_next_window(message);
                    return None;
                }
            }
            _ => {}
        }
        Some(favorite.clone())
    }

    fn remove_favorite_from(&mut self, owner: HWND, favorite: &Favorite) -> Option<String> {
        let name = self.settings.favorites.label(favorite);
        self.save_favorites_from(owner, |favorites| favorites.remove(favorite))
            .then(|| format!("Usunięto z ulubionych. {name}"))
    }

    unsafe fn choose_favorite_assignment(&mut self, favorite: &Favorite) {
        let favorites = &self.settings.favorites;
        let current = favorites.slot_for(favorite);
        let bindings = &self.settings.keyboard_shortcuts;
        let remove_index = SLOT_ORDER.len();
        let mut entries: Vec<_> = SLOT_ORDER.into_iter().map(|slot| {
            let key = slot_label(slot);
            let shortcut = bindings.labels(PanelAction::FavoriteSlot(slot));
            let slot_description = if shortcut.is_empty() { format!("Klawisz {key}") } else { shortcut };
            let name = favorites.assigned_to(slot)
                .map_or_else(|| "wolne".to_string(), |entry| favorites.label(entry));
            let here = if current == Some(slot) { ", bieżące przypisanie" } else { "" };
            Entry {
                target: Target::Choice(usize::from(slot)),
                label: format!("{slot_description}, {name}{here}"),
                search_name: Some(format!("{key} {name}")),
            }
        }).collect();
        if current.is_some() {
            entries.push(Entry { target: Target::Choice(remove_index), label: "Usuń przypisanie skrótu".into(), search_name: None });
        }
        match command_picker::show_at(self.hwnd, command_picker::Mode::FavoriteAssignments,
            &entries, current.map(|slot| Target::Choice(usize::from(slot))), &self.nvda)
        {
            Ok(Some(Target::Choice(index))) if index == remove_index => {
                if self.save_favorites(|favorites| favorites.unassign(favorite)) {
                    self.notify_in_next_window("Usunięto przypisanie skrótu");
                }
            }
            Ok(Some(Target::Choice(index))) => self.assign_favorite(index as u8, favorite),
            Err(error) => self.report_error(error),
            _ => {}
        }
    }

    pub(super) fn toggle_numbered_file_open(&mut self) {
        let enabled = !self.settings.favorites.options.open_file_on_shortcut;
        if self.save_favorites(|favorites| favorites.options.open_file_on_shortcut = enabled) {
            unsafe {
                self.create_menu();
            }
            self.notify(if enabled {
                "Skrót cyfrowy będzie otwierać ulubiony plik"
            } else {
                "Skrót cyfrowy będzie wskazywać ulubiony plik w panelu"
            });
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn extra_keys_keep_existing_assignments_and_previous_profile_compatibility() {
        let legacy = serde_json::json!({ "shortcuts": [null, null, null, null, null, null, null, null, null, null] });
        let options: FavoriteOptions = serde_json::from_value(legacy).unwrap();
        let mut favorites = Favorites { options, ..Favorites::default() };
        let one = Favorite::local(FavoriteKind::Folder, PathBuf::from(r"C:\Pierwszy"));
        let minus = Favorite::local(FavoriteKind::File, PathBuf::from(r"C:\Minus.txt"));
        let equals = Favorite::local(FavoriteKind::Folder, PathBuf::from(r"C:\Równa się"));
        favorites.assign(1, &one);
        favorites.assign(10, &minus);
        favorites.assign(11, &equals);
        let saved = serde_json::to_value(&favorites.options).unwrap();
        assert_eq!(saved["shortcuts"].as_array().unwrap().len(), 10);
        let older: [Option<Favorite>; 10] = serde_json::from_value(saved["shortcuts"].clone()).unwrap();
        assert_eq!(older[1], Some(one));
        favorites.options = serde_json::from_value(saved).unwrap();
        assert_eq!(favorites.assigned_to(10), Some(&minus));
        assert_eq!(favorites.assigned_to(11), Some(&equals));
        favorites.unassign(&minus);
        assert!(favorites.assigned_to(10).is_none());
        assert!(favorites.entries().any(|entry| entry == minus));
    }

    #[test]
    fn all_favorite_slots_match_their_commands_bindings_and_profiles() {
        let bindings = shortcut_bindings::Bindings::default();
        for slot in SLOT_ORDER {
            for (action, modifiers) in [
                (PanelAction::FavoriteSlot(slot), Modifiers::CONTROL_SHIFT),
                (PanelAction::AssignFavoriteSlot(slot), Modifiers::CONTROL_SHIFT_ALT),
            ] {
                assert_eq!(PanelAction::from_wparam(action.as_wparam()), Some(action));
                assert_eq!(bindings.action_for_key(slot_key(slot), modifiers), Some(action));
                assert!(bindings.labels(action).ends_with(slot_label(slot)));
            }
        }
    }

    #[test]
    fn favorite_help_and_actions_use_current_panel_bindings_and_windows_paths() {
        use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_DELETE, VK_F2, VK_F8};

        let mut bindings = shortcut_bindings::Bindings::default();
        let action_for = |bindings: &shortcut_bindings::Bindings, key, modifiers| {
            bindings.action_for_key(key, modifiers).and_then(FavoriteAction::from_panel_action)
        };
        assert_eq!(action_for(&bindings, VK_F2, Modifiers::NONE), Some(FavoriteAction::Rename));
        assert_eq!(action_for(&bindings, VK_DELETE, Modifiers::NONE), Some(FavoriteAction::Remove));
        assert_eq!(action_for(&bindings, b'D' as u16, Modifiers::CONTROL_SHIFT), Some(FavoriteAction::Remove));
        assert_eq!(FavoriteAction::Remove.help_label(&bindings), "Delete, F8, Ctrl+Shift+D – Usuń wpis z ulubionych");
        assert_eq!(action_for(&bindings, VK_DELETE, Modifiers::SHIFT), None);
        assert_eq!(FavoriteAction::CopyPath.help_label(&bindings), "Alt+Shift+C – Kopiuj ścieżkę");
        bindings.replace(PanelAction::Rename, vec![shortcut_bindings::KeyChord::new(VK_F8, Modifiers::NONE)]);
        assert_eq!(action_for(&bindings, VK_F2, Modifiers::NONE), None);
        assert_eq!(action_for(&bindings, VK_F8, Modifiers::NONE), Some(FavoriteAction::Rename));
        assert_eq!(FavoriteAction::Rename.help_label(&bindings), "F8 – Zmień nazwę wpisu…");
        let local = Favorite::local(FavoriteKind::Folder, PathBuf::from(r"C:\Próba"));
        let remote = Favorite { profile_id: Some("WebDAV".into()), ..local.clone() };
        assert!(FavoriteAction::CopyPath.is_available(&local));
        assert!(!FavoriteAction::CopyPath.is_available(&remote));
        assert!(FavoriteAction::Rename.is_available(&remote));
        assert!(FavoriteAction::Remove.is_available(&remote));
    }

    fn file(path: &str) -> Favorite {
        Favorite::local(FavoriteKind::File, PathBuf::from(path))
    }

    #[test]
    fn local_move_preserves_aliases_and_slots_for_folders_and_descendants() {
        let from = PathBuf::from(r"D:\Stare\Projekty");
        let to = PathBuf::from(r"D:\Nowe\Projekty (2)");
        let folder = Favorite::local(FavoriteKind::Folder, from.clone());
        let document = Favorite::local(FavoriteKind::File, from.join(r"Dane\Plan.md"));
        let remote = Favorite {
            kind: FavoriteKind::File,
            path: document.path.clone(),
            profile_id: Some("webdav-test".to_owned()),
        };
        let mut favorites = Favorites::default();
        favorites.assign(1, &folder);
        favorites.assign(10, &document);
        favorites.assign(11, &remote);
        favorites.name(&folder, "Projekty robocze");
        favorites.name(&document, "Plan zespołu");
        let (changed, collision) = favorites.follow_local_move(&from, &to);
        assert!(changed);
        assert!(collision.is_none());
        let moved_folder = Favorite::local(FavoriteKind::Folder, to.clone());
        let moved_file = Favorite::local(FavoriteKind::File, to.join(r"Dane\Plan.md"));
        assert_eq!(favorites.assigned_to(1), Some(&moved_folder));
        assert_eq!(favorites.assigned_to(10), Some(&moved_file));
        assert_eq!(favorites.assigned_to(11), Some(&remote));
        assert_eq!(favorites.label(&moved_folder), "Projekty robocze");
        assert_eq!(favorites.label(&moved_file), "Plan zespołu");
        let mut changes = file_undo::Changes::default();
        changes.record_move(&to, &from);
        assert!(favorites.retarget_after_undo(&changes, &mut Vec::new()));
        assert_eq!(favorites.assigned_to(1), Some(&folder));
        assert_eq!(favorites.assigned_to(10), Some(&document));
        assert_eq!(favorites.assigned_to(11), Some(&remote));
    }

    #[test]
    fn undo_restores_merged_favorites_without_reusing_a_reassigned_slot() {
        let source = file(r"D:\Stare\Plan.md");
        let destination = file(r"D:\Nowe\Plan.md");
        let unrelated = file(r"D:\Nowe\Raport.md");
        let mut favorites = Favorites::default();
        favorites.assign(1, &source);
        favorites.assign(2, &destination);
        favorites.name(&source, "Plan roboczy");
        favorites.name(&destination, "Plan zatwierdzony");
        let (_, collision) = favorites.follow_local_move(&source.path, &destination.path);
        assert_eq!(favorites.files, [destination.path.clone()]);
        assert_eq!(favorites.assigned_to(1), Some(&destination));
        assert_eq!(favorites.assigned_to(2), None);
        assert_eq!(favorites.label(&destination), "Plan roboczy");

        favorites.assign(2, &unrelated);
        favorites.assign(3, &destination);
        favorites.name(&destination, "Plan do sprawdzenia");
        let mut changes = file_undo::Changes::default();
        changes.record_move(&destination.path, &source.path);
        let mut collisions = collision.into_iter().collect();
        assert!(favorites.retarget_after_undo(&changes, &mut collisions));
        assert!(collisions.is_empty());
        assert_eq!(favorites.assigned_to(2), Some(&unrelated));
        assert_eq!(favorites.assigned_to(3), Some(&source));
        assert_eq!(favorites.slot_for(&destination), None);
        assert_eq!(favorites.label(&source), "Plan do sprawdzenia");
        assert_eq!(favorites.label(&destination), "Plan zatwierdzony");
    }

    #[test]
    fn undo_preserves_the_original_destination_favorite_without_creating_a_source_favorite() {
        let source = file(r"D:\Stare\Plan.md");
        let destination = file(r"D:\Nowe\Plan.md");
        let mut favorites = Favorites::default();
        favorites.assign(4, &destination);
        let (changed, collision) = favorites.follow_local_move(&source.path, &destination.path);
        assert!(!changed);
        let mut changes = file_undo::Changes::default();
        changes.record_move(&destination.path, &source.path);
        assert!(!favorites.retarget_after_undo(&changes, &mut collision.into_iter().collect()));
        assert_eq!(favorites.files, [destination.path.clone()]);
        assert_eq!(favorites.assigned_to(4), Some(&destination));
    }

    #[test]
    fn identical_favorite_names_in_equal_parent_names_have_distinct_descriptions() {
        let app = AppState::with_settings(AppSettings::default()).unwrap();
        let first = file(r"D:\Warszawa\Raporty\Notatki.md");
        let second = file(r"D:\Gdańsk\Raporty\Notatki.md");
        let third = file(r"D:\Kraków\Dokumenty\Notatki.md");
        let single = file(r"D:\Warszawa\Raporty\Plan.md");
        let labels = app.favorite_descriptions(&[&first, &second, &third, &single]);
        assert!(labels[0].contains(r"ścieżka D:\Warszawa\Raporty\Notatki.md"));
        assert!(labels[1].contains(r"ścieżka D:\Gdańsk\Raporty\Notatki.md"));
        assert_eq!(labels[2], "Notatki.md, plik, folder Dokumenty, dysk D");
        assert_eq!(labels[3], "Plan.md");
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn legacy_lists_keep_folders_and_files_and_start_without_slots() {
        let persisted = serde_json::from_str::<PersistedAppSettings>(
            r#"{
            "favorite_directories":["D:\\Dokumenty"],
            "favorite_files":["D:\\Notatka.md"]
        }"#,
        )
        .unwrap();
        let favorites = Favorites {
            directories: persisted.favorite_directories,
            files: persisted.favorite_files,
            options: persisted.favorite_options,
        };
        assert_eq!(favorites.entries().count(), 2);
        assert_eq!(favorites.assigned_to(0), None);
        assert!(!favorites.options.open_file_on_shortcut);
    }

    #[test]
    fn slots_reassign_without_removing_displaced_favorites() {
        let mut favorites = Favorites::default();
        let first = file(r"D:\Dokumenty\Pierwszy.md");
        let second = file(r"D:\Dokumenty\Drugi.md");
        favorites.assign(0, &first);
        assert_eq!(favorites.assigned_to(0), Some(&first));
        favorites.assign(0, &second);
        assert_eq!(favorites.assigned_to(0), Some(&second));
        assert!(favorites.files.contains(&first.path));
        favorites.assign(4, &second);
        assert_eq!(favorites.assigned_to(0), None);
        assert_eq!(favorites.assigned_to(4), Some(&second));
    }

    #[test]
    fn favorite_rows_show_only_entries_with_names_before_their_assigned_keys() {
        let mut favorites = Favorites::default();
        let previous = file(r"D:\Dokumenty\Poprzedni.md");
        let replacement = file(r"D:\Dokumenty\Nowy.md");
        let last = file(r"D:\Dokumenty\Ostatni.md");
        favorites.assign(5, &previous);
        favorites.assign(11, &last);
        let rows = |favorites: &Favorites| {
            let list: Vec<_> = favorites.entries().collect();
            let descriptions: Vec<_> = list.iter().map(|favorite| favorites.label(favorite)).collect();
            favorites.picker_entries(&list, &descriptions, &Bindings::default())
        };
        assert_eq!(rows(&favorites)[0].label, "Poprzedni.md, 5");
        favorites.assign(5, &replacement);
        let replaced = rows(&favorites);
        assert_eq!(replaced[0].label, "Nowy.md, 5");
        assert_eq!(replaced[1].label, "Ostatni.md, równa się");
        assert_eq!(replaced[2].label, "Poprzedni.md");
        favorites.remove(&replacement);
        let removed = rows(&favorites);
        assert_eq!(removed[0].label, "Ostatni.md, równa się");
        assert_eq!(removed.len(), 2);
        assert_eq!(favorites.assigned_to(5), None);
    }

    #[test]
    fn toggling_one_favorite_clears_its_slot_and_alias_only() {
        let mut favorites = Favorites::default();
        let first = file(r"D:\Dokumenty\Pierwszy.md");
        let second = file(r"D:\Dokumenty\Drugi.md");
        assert!(favorites.toggle(&first));
        favorites.assign(4, &first);
        favorites.name(&first, "Poprzednia nazwa");
        favorites.assign(5, &second);
        assert!(!favorites.toggle(&first));
        assert_eq!(favorites.assigned_to(4), None);
        assert_eq!(favorites.assigned_to(5), Some(&second));
        assert_eq!(favorites.files, [second.path]);
        assert!(favorites.toggle(&first));
        assert_eq!(favorites.label(&first), "Pierwszy.md");
    }

    #[test]
    fn relocation_keeps_alias_and_slot_and_removal_clears_the_shortcut() {
        let mut favorites = Favorites::default();
        let old = file(r"D:\Stare\Koncert.wav");
        let new = file(r"D:\Nowe\Koncert.wav");
        favorites.assign(4, &old);
        favorites.name(&old, "Koncert grudniowy");
        favorites.relocate(&old, &new);
        assert_eq!(favorites.assigned_to(4), Some(&new));
        assert_eq!(favorites.label(&new), "Koncert grudniowy");
        let restored: FavoriteOptions =
            serde_json::from_str(&serde_json::to_string(&favorites.options).unwrap()).unwrap();
        assert_eq!(restored.shortcuts[4], Some(new.clone()));
        favorites.remove(&new);
        assert_eq!(favorites.assigned_to(4), None);
        assert_eq!(favorites.entries().count(), 0);
    }

    #[test]
    fn migrated_profile_keeps_its_identity_when_renamed_and_remote_favorites_store_no_credentials()
    {
        let original = NetworkResource {
            host: "localhost".into(),
            protocol: NetworkProtocol::Sftp,
            username: "test".into(),
            password: "example".into(),
            default_directory: "/data".into(),
            ..NetworkResource::default()
        };
        let mut settings = AppSettings {
            network_resources: vec![original.clone()],
            left_panel_location: original.as_remote_location().map(PanelLocation::Remote),
            ..AppSettings::default()
        };
        settings.migrate_network_profile_ids();
        let profile_id = settings.network_resources[0].profile_id.clone();
        assert!(!profile_id.is_empty());
        let Some(PanelLocation::Remote(panel)) = &settings.left_panel_location else {
            panic!("expected remote panel");
        };
        assert_eq!(panel.original_resource.profile_id, profile_id);
        let remote = Favorite {
            kind: FavoriteKind::File,
            path: PathBuf::from("/data/Plan.md"),
            profile_id: Some(profile_id.clone()),
        };
        settings.favorites.assign(3, &remote);
        let persisted = serde_json::to_string(&settings.favorites.options).unwrap();
        assert!(persisted.contains("/data/Plan.md"));
        assert!(!persisted.contains("localhost") && !persisted.contains("example"));
        settings.network_resources[0].display_name = "Nowa nazwa".into();
        settings.migrate_network_profile_ids();
        assert_eq!(settings.network_resources[0].profile_id, profile_id);
        let mut app = AppState::with_settings(settings).unwrap();
        assert!(app.favorite_profile_available(&remote));
        app.settings.network_resources.clear();
        assert!(!app.favorite_profile_available(&remote));
        assert_eq!(app.settings.favorites.assigned_to(3), Some(&remote));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }
}

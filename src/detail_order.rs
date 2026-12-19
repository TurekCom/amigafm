//! Ordered details. Persist small, fixed-size slots so copying panel options
//! never allocates and old profiles keep the familiar general checkboxes.
use super::{AppState, EntryKind, PanelEntry, PanelLocation, ViewOptions, format_bytes};
use serde::{Deserialize, Serialize};

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Field {
    Duration,
    Bitrate,
    Size,
    Frequency,
    Channels,
    Allocated,
    Text,
    Documents,
    Words,
    Dimensions,
    Signature,
    Name,
    Files,
    Subfolders,
    Kind,
    Created,
    Modified,
    Panel,
    Folder,
    Position,
}
use Field::*;
impl Field {
    pub(super) fn label(self, scope: Scope) -> &'static str {
        match self {
            Duration if scope == Scope::Directory => "Łączny czas nagrań",
            Duration => "Czas trwania nagrania",
            Bitrate => "Bitrate w kbps",
            Size if scope == Scope::Directory => "Łączny rozmiar",
            Size => "Rozmiar",
            Frequency => "Częstotliwość próbkowania",
            Channels => "Kanały dźwięku",
            Allocated => "Miejsce na dysku, gdy różni się od rozmiaru",
            Text if scope == Scope::Directory => "Liczba znaków ze spacjami",
            Text => "Znaki ze spacjami i wyrazy w dokumencie",
            Documents => "Liczba dokumentów z policzonym tekstem",
            Words => "Liczba wyrazów",
            Dimensions => "Wymiary obrazu",
            Signature => "Podpis i wydawca programu",
            Name => "Nazwa pozycji",
            Files => "Liczba plików",
            Subfolders => "Liczba podfolderów",
            Kind => "Typ pliku",
            Created => "Data utworzenia",
            Modified => "Data modyfikacji",
            Panel => "Nazwa panelu",
            Folder => "Nazwa bieżącego folderu",
            Position => "Pozycja na liście",
        }
    }
}

pub(super) const CAPACITY: usize = 10;
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Scope {
    File,
    Directory,
    Row,
    Status,
    Title,
}
pub(super) const SCOPES: [Scope; 5] = [
    Scope::File,
    Scope::Directory,
    Scope::Row,
    Scope::Status,
    Scope::Title,
];
impl Scope {
    pub(super) fn label(self) -> &'static str {
        match self {
            Self::File => "Szczegóły pliku na żądanie",
            Self::Directory => "Szczegóły folderu na żądanie",
            Self::Row => "Informacje po nazwie na liście",
            Self::Status => "Pasek stanu podczas nawigacji",
            Self::Title => "Dodatkowe informacje w tytule okna",
        }
    }
    pub(super) fn fields(self) -> &'static [Field] {
        match self {
            Self::File => &[
                Duration, Bitrate, Size, Frequency, Channels, Allocated, Text, Dimensions,
                Signature, Name,
            ],
            Self::Directory => &[Duration, Files, Subfolders, Size, Text, Name, Documents, Words],
            Self::Row => &[Size, Kind, Created, Modified],
            Self::Status | Self::Title => {
                &[Name, Folder, Panel, Position, Size, Kind, Created, Modified]
            }
        }
    }
}

// Order is indexed by the immutable field slots above, never by display text.
#[derive(Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
struct Layout {
    order: [u8; CAPACITY],
    enabled: u16,
}
impl Layout {
    fn new(enabled: u16) -> Self {
        Self {
            order: std::array::from_fn(|i| i as u8),
            enabled,
        }
    }
    fn slot(&self, scope: Scope, pos: usize) -> usize {
        let n = scope.fields().len();
        let mut used = 0u16;
        for &idx in &self.order[..n] {
            if usize::from(idx) >= n || (used & (1 << idx)) != 0 {
                return pos;
            }
            used |= 1 << idx;
        }
        usize::from(self.order[pos])
    }
}
#[derive(Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(from = "SavedReading")]
pub(super) struct Reading {
    layouts: [Layout; 5],
    separate_disk_size: bool,
    separate_folder_counts: bool,
}

#[derive(Deserialize)]
struct SavedReading {
    layouts: [Layout; 5],
    #[serde(default)]
    separate_disk_size: bool,
    #[serde(default)]
    separate_folder_counts: bool,
}
impl From<SavedReading> for Reading {
    fn from(saved: SavedReading) -> Self {
        let mut layouts = saved.layouts;
        // Only migrate the unchanged old file layout once. An explicit opt-in
        // may later have exactly the same mask as the original default.
        if !saved.separate_disk_size && layouts[0] == Layout::new(0x1ff) {
            layouts[0] = Self::default().layouts[0];
        }
        if !saved.separate_folder_counts {
            let at = Scope::Directory as usize;
            layouts[at] = layouts[at].split_folder_counts();
        }
        Self { layouts, separate_disk_size: true, separate_folder_counts: true }
    }
}
const FOLDER_COUNTS: u16 = (1 << 4) | (1 << 6) | (1 << 7);
impl Layout {
    fn split_folder_counts(self) -> Self {
        // Old slot 4 was spoken as a single block. Expand it in place,
        // keeping all the other fields in the user's existing order.
        let mut result = Self::new(self.enabled | FOLDER_COUNTS);
        let mut pos = 0;
        for i in 0..6 {
            let slot = self.slot(Scope::Directory, i);
            if slot == 4 {
                result.order[pos..pos + 3].copy_from_slice(&[6, 4, 7]);
                pos += 3;
            } else {
                result.order[pos] = slot as u8;
                pos += 1;
            }
        }
        result
    }
}
impl Default for Reading {
    fn default() -> Self {
        Self {
            separate_disk_size: true,
            separate_folder_counts: true,
            layouts: [
                Layout::new(0x1df), // Size on disk is opt-in.
                Layout::new(0x1f).split_folder_counts(),
                Layout::new(0),
                Layout::new(1),
                Layout::new(0),
            ],
        }
    }
}
impl ViewOptions {
    pub(super) fn detail_field(&self, scope: Scope, pos: usize) -> Field {
        let layout = &self.reading.layouts[scope as usize];
        scope.fields()[layout.slot(scope, pos)]
    }
    pub(super) fn reads(&self, scope: Scope, field: Field) -> bool {
        match (scope, field) {
            (Scope::Row, Size) => self.show_size,
            (Scope::Row, Kind) => self.show_type,
            (Scope::Row, Created) => self.show_created,
            (Scope::Row, Modified) => self.show_modified,
            (Scope::Directory, Text | Words | Documents) if !self.count_folder_text => false,
            _ => scope
                .fields()
                .iter()
                .position(|&f| f == field)
                .is_some_and(|slot| {
                    self.reading.layouts[scope as usize].enabled & (1 << slot) != 0
                }),
        }
    }
    pub(super) fn set_field(&mut self, scope: Scope, field: Field, enabled: bool) {
        match (scope, field) {
            (Scope::Row, Size) => self.show_size = enabled,
            (Scope::Row, Kind) => self.show_type = enabled,
            (Scope::Row, Created) => self.show_created = enabled,
            (Scope::Row, Modified) => self.show_modified = enabled,
            (Scope::Directory, Text | Words | Documents) => {
                let slot = scope.fields().iter().position(|&f| f == field).unwrap();
                let mask = &mut self.reading.layouts[scope as usize].enabled;
                if enabled {
                    if !self.count_folder_text { *mask &= !FOLDER_COUNTS; }
                    *mask |= 1 << slot;
                    self.count_folder_text = true;
                } else {
                    *mask &= !(1 << slot);
                    if *mask & FOLDER_COUNTS == 0 {
                        self.count_folder_text = false;
                        *mask |= FOLDER_COUNTS;
                    }
                }
            }
            _ => {
                if let Some(slot) = scope.fields().iter().position(|&f| f == field) {
                    let mask = &mut self.reading.layouts[scope as usize].enabled;
                    if enabled {
                        *mask |= 1 << slot
                    } else {
                        *mask &= !(1 << slot)
                    }
                }
            }
        }
    }
    pub(super) fn move_field(&mut self, scope: Scope, pos: usize, dest: usize) {
        let layout = &mut self.reading.layouts[scope as usize];
        let n = scope.fields().len();
        if pos < n && dest < n {
            let mut order = Layout::new(0).order;
            for (p, value) in order[..n].iter_mut().enumerate() {
                *value = layout.slot(scope, p) as u8;
            }
            order.swap(pos, dest);
            layout.order = order;
        }
    }
    pub(super) fn reset_scope(&mut self, scope: Scope) {
        let defaults = Self::default();
        self.reading.layouts[scope as usize] = defaults.reading.layouts[scope as usize];
        for &field in scope.fields() {
            self.set_field(scope, field, defaults.reads(scope, field));
        }
    }
    pub(super) fn detail_parts(
        &self,
        scope: Scope,
        mut get: impl FnMut(Field) -> Option<String>,
    ) -> Vec<String> {
        (0..scope.fields().len())
            .filter_map(|pos| {
                let field = self.detail_field(scope, pos);
                if self.reads(scope, field) {
                    get(field).filter(|s| !s.trim().is_empty())
                } else {
                    None
                }
            })
            .collect()
    }
    pub(super) fn sentence(
        &self,
        scope: Scope,
        get: impl FnMut(Field) -> Option<String>,
    ) -> String {
        let mut result = String::new();
        for part in self.detail_parts(scope, get) {
            if !result.is_empty() {
                result.push(' ');
            }
            result.push_str(part.trim());
            if !result.ends_with(['.', '!', '?']) {
                result.push('.');
            }
        }
        if result.is_empty() {
            "Brak dostępnych informacji w wybranych polach.".into()
        } else {
            result
        }
    }
}
impl PanelEntry {
    pub(super) fn metadata_detail(&self, field: Field, visual: bool) -> Option<String> {
        match field {
            Size if visual || self.kind == EntryKind::File => self
                .size_bytes
                .map(|n| format!("rozmiar {}", format_bytes(n))),
            Kind if visual || self.kind == EntryKind::File => {
                self.type_label.as_ref().map(|s| format!("typ {s}"))
            }
            Created => self.created_label.as_ref().map(|s| {
                if visual {
                    format!("utw. {s}")
                } else {
                    format!("data utworzenia {s}")
                }
            }),
            Modified => self.modified_label.as_ref().map(|s| {
                if visual {
                    format!("modyf. {s}")
                } else {
                    format!("data modyfikacji {s}")
                }
            }),
            _ => None,
        }
    }
}

impl AppState {
    pub(super) unsafe fn update_detail_title(&self, force: bool) {
        if self.hwnd.is_null()
            || (!force && self.view_options.reading.layouts[Scope::Title as usize].enabled == 0)
        {
            return;
        }
        let next = self.caption();
        if super::read_window_text(self.hwnd) != next {
            super::SetWindowTextW(self.hwnd, super::wide(&next).as_ptr());
        }
    }
    fn navigation_fields(&self, scope: Scope) -> String {
        let panel = &self.panels[self.active_panel];
        let entry = panel.selected_entry();
        self.view_options
            .detail_parts(scope, |f| match f {
                Name => entry.map(|i| {
                    let marked = i.mark_key().is_some_and(|path| panel.marked.contains(path));
                    i.accessible_label(marked, ViewOptions::default(), None)
                }),
                Panel => Some(panel.title.to_owned()),
                Folder => match &panel.location {
                    PanelLocation::Filesystem(path) => path
                        .file_name()
                        .and_then(|s| s.to_str())
                        .map(str::to_string),
                    PanelLocation::Archive(archive) => archive
                        .archive_path
                        .file_name()
                        .and_then(|s| s.to_str())
                        .map(str::to_string),
                    _ => None,
                },
                Position => panel
                    .filter
                    .row_index(panel.selected, panel.entries.len())
                    .map(|i| format!("{} z {}", i + 1, panel.filter.len(panel.entries.len()))),
                _ => entry.and_then(|e| e.metadata_detail(f, false)),
            })
            .join(", ")
    }
    pub(super) fn navigation_status(&self, fallback: &str) -> String {
        let parts = self.navigation_fields(Scope::Status);
        if parts.is_empty() {
            return fallback.to_owned();
        }
        let panel = &self.panels[self.active_panel];
        let end = panel
            .filter
            .row_index(panel.selected, panel.entries.len())
            .is_some_and(|r| r + 1 == panel.filter.len(panel.entries.len()));
        if end {
            format!("{parts}, koniec listy")
        } else {
            parts
        }
    }
    pub(super) fn caption(&self) -> String {
        let parts = self.navigation_fields(Scope::Title);
        if parts.is_empty() {
            super::APP_DISPLAY_NAME.to_owned()
        } else {
            format!("{parts} – {}", super::APP_DISPLAY_NAME)
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn a_single_file_size_is_the_default_and_opt_in_survives_reopening() {
        let mut options = ViewOptions::default();
        assert!(options.reads(Scope::File, Size));
        assert!(!options.reads(Scope::File, Allocated));
        options.set_field(Scope::File, Allocated, true);
        let mut saved = serde_json::to_value(options.reading).unwrap();
        let recovered: Reading = serde_json::from_value(saved.clone()).unwrap();
        assert!(recovered == options.reading);
        saved.as_object_mut().unwrap().remove("separate_disk_size");
        let migrated: Reading = serde_json::from_value(saved.clone()).unwrap();
        assert!(migrated == Reading::default());
        saved["layouts"][0]["order"] = serde_json::json!([2,1,0,3,4,5,6,7,8,9]);
        options.reading = serde_json::from_value(saved).unwrap();
        assert!(options.reads(Scope::File, Allocated));
        assert_eq!(options.detail_field(Scope::File, 0), Size);
        options.reset_scope(Scope::File);
        assert!(!options.reads(Scope::File, Allocated));
    }
    #[test]
    fn split_counts_in_place_and_keep_hidden_fields_independent() {
        let mut options = ViewOptions::default();
        let mut saved = serde_json::to_value(options.reading).unwrap();
        saved.as_object_mut().unwrap().remove("separate_folder_counts");
        saved["layouts"][1] = serde_json::json!({"order":[4,1,5,0,2,3,6,7,8,9],"enabled":31});
        options.reading = serde_json::from_value(saved).unwrap();
        let scope = Scope::Directory;
        assert_eq!([0,1,2,3,4].map(|i| options.detail_field(scope,i)), [Documents,Text,Words,Files,Name]);
        options.set_field(scope, Documents, false);
        options.set_field(scope, Words, false);
        options.move_field(scope,1,0);
        let mut options: ViewOptions = serde_json::from_str(&serde_json::to_string(&options).unwrap()).unwrap();
        assert!(options.reads(scope, Text) && options.reads(scope, Files));
        assert!(!options.reads(scope, Documents) && !options.reads(scope, Words));
        assert_eq!(options.detail_field(scope,0),Text);
        options.set_field(scope,Text,false);
        assert!(!options.count_folder_text);
        options.set_field(scope, Words, true);
        assert!(!options.reads(scope,Text) && options.reads(scope,Words));
        options.reset_scope(scope);
        assert!(options.reads(scope, Documents) && options.reads(scope, Words));
    }
    #[test]
    fn old_profiles_keep_general_and_folder_flags() {
        let options: ViewOptions =
            serde_json::from_str(r#"{"show_modified":true,"count_folder_text":false}"#).unwrap();
        assert!(options.reads(Scope::Row, Modified));
        assert!(!options.reads(Scope::Directory, Text));
        assert!(options.reads(Scope::Directory, Duration));
        assert!(options.reads(Scope::File, Text));
        assert_eq!(options.detail_field(Scope::File, 0), Duration);
        assert_eq!(options.detail_field(Scope::File, 1), Bitrate);
        assert_eq!(options.detail_field(Scope::File, 2), Size);
        assert!(!options.reads(Scope::Title, Name));
    }
    #[test]
    fn reading_scopes_persist_independently_and_recover_from_bad_rank() {
        let mut options = ViewOptions::default();
        for scope in SCOPES {
            assert!(scope.fields().len() <= CAPACITY);
            for &field in scope.fields() {
                let name = field.label(scope);
                assert!(!name.is_empty() && !name.contains(['{', '}']));
            }
        }
        options.move_field(Scope::File, 2, 1);
        options.move_field(Scope::File, 1, 0);
        options.set_field(Scope::File, Bitrate, false);
        options.set_field(Scope::Title, Name, true);
        options.set_field(Scope::Row, Size, true);
        let mut saved: ViewOptions =
            serde_json::from_str(&serde_json::to_string(&options).unwrap()).unwrap();
        assert!(saved == options);
        assert!(saved.show_size);
        let render = |o: ViewOptions| {
            o.sentence(Scope::File, |f| match f {
                Duration => Some("3:56".into()),
                Bitrate => Some("128 kbps".into()),
                Size => Some("3 MB".into()),
                _ => None,
            })
        };
        assert_eq!(render(saved), "3 MB. 3:56.");
        saved.reset_scope(Scope::File);
        assert_eq!(render(saved), "3:56. 128 kbps. 3 MB.");
        assert!(saved.reads(Scope::Title, Name));
        saved.reading.layouts[0].order = [255; CAPACITY];
        assert_eq!(render(saved), "3:56. 128 kbps. 3 MB.");
        saved.move_field(Scope::File, 0, 1);
        assert_eq!(render(saved), "128 kbps. 3:56. 3 MB.");
    }
}

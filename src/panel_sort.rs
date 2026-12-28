use std::cmp::Reverse;
use std::{path::Path, time::SystemTime};

use serde::{Deserialize, Serialize};

use super::name_order::name_key;
use super::{EntryKind, PanelEntry, IDM_SORT_EXTENSION, IDM_SORT_FIRST, IDM_SORT_TOGGLE_FIRST};

#[cfg(test)]
mod tests {
    use super::*;
    use std::time::{Duration, UNIX_EPOCH};

    fn row(name: &str, dir: bool, size: Option<u64>, created: u64, modified: u64) -> PanelEntry {
        let mut row = PanelEntry::loading();
        row.name = name.to_owned();
        row.kind = if dir {
            EntryKind::Directory
        } else {
            EntryKind::File
        };
        row.type_label = name.rsplit_once('.').map(|(_, ext)| ext.to_owned());
        row.size_bytes = size;
        row.created_label = Some(EntryDate::Timestamp(
            UNIX_EPOCH + Duration::from_secs(created),
        ));
        row.modified_label = Some(EntryDate::Timestamp(
            UNIX_EPOCH + Duration::from_secs(modified),
        ));
        row
    }

    #[test]
    fn sorts_in_both_directions_even_if_columns_are_hidden() {
        let a = row("A.zip", false, Some(40), 30, 2);
        let b = row("b.txt", false, Some(4), 20, 10);
        for (by, first) in [
            (SortBy::Name, "A.zip"),
            (SortBy::Created, "b.txt"),
            (SortBy::Modified, "A.zip"),
            (SortBy::Size, "b.txt"),
            (SortBy::Type, "b.txt"),
            (SortBy::Extension, "b.txt"),
        ] {
            for descending in [false, true] {
                let mut entries = vec![b.clone(), a.clone()];
                PanelSort {
                    by,
                    descending,
                    folders_first: false,
                }
                .apply(&mut entries);
                assert_eq!(entries[usize::from(descending)].name, first);
            }
        }
    }

    #[test]
    fn folder_preference_and_missing_values_are_independent_of_direction() {
        let file = row("A.zip", false, Some(0), 0, 0);
        let dir = row("Z", true, None, 0, 0);
        for descending in [false, true] {
            for folders_first in [true, false] {
                let mut entries = vec![file.clone(), dir.clone()];
                PanelSort {
                    by: SortBy::Size,
                    descending,
                    folders_first,
                }
                .apply(&mut entries);
                assert_eq!(entries[0].kind == EntryKind::Directory, folders_first);
            }
        }
        let opts: crate::ViewOptions = serde_json::from_str(r#"{"show_size":true}"#).unwrap();
        assert!(opts.sort.folders_first && !opts.sort.descending && opts.sort.by == SortBy::Name);
    }

    #[test]
    fn extension_is_distinct_from_type_and_missing_extensions_stay_last() {
        let mut a = row("a.ZIP", false, None, 1, 1);
        a.type_label = Some("Aplikacja".to_owned());
        let mut b = row("z.ArC", false, None, 0, 0);
        b.type_label = Some("Dokument".to_owned());
        let plain = row("bez rozszerzenia", false, None, 0, 0);
        let folder = row("Katalog.ZIP", true, None, 0, 0);
        let mut files = vec![a, b, plain, folder];
        let sort = PanelSort::default().cycle(SortBy::Extension);
        assert!(!sort.descending);
        sort.apply(&mut files);
        assert_eq!(files.iter().map(|file| file.name.as_str()).collect::<Vec<_>>(),
            ["Katalog.ZIP", "z.ArC", "a.ZIP", "bez rozszerzenia"]);
        let sort = sort.cycle(SortBy::Extension);
        assert!(sort.descending);
        sort.apply(&mut files);
        assert_eq!(files.iter().map(|file| file.name.as_str()).collect::<Vec<_>>(),
            ["Katalog.ZIP", "a.ZIP", "z.ArC", "bez rozszerzenia"]);
        sort.cycle(SortBy::Type).apply(&mut files);
        assert_eq!(files[1].name, "a.ZIP");
    }
}

#[derive(Clone, Debug, Eq, Ord, PartialEq, PartialOrd)]
pub(super) enum EntryDate {
    Timestamp(SystemTime),
    Archive(String), // 7-Zip lists dates in sortable ISO order.
}

impl std::fmt::Display for EntryDate {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Timestamp(time) => {
                f.write_str(&super::format_system_time_label(*time).unwrap_or_default())
            }
            Self::Archive(text) => f.write_str(text),
        }
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[repr(u8)]
pub(super) enum SortBy {
    #[default]
    Name,
    Created,
    Modified,
    Type,
    Size,
    Extension,
}

impl SortBy {
    const BY_ID: [Self; 6] = [Self::Name, Self::Created, Self::Modified, Self::Type, Self::Size, Self::Extension];
    pub(super) const MENU_ORDER: [Self; 6] = [
        Self::Name, Self::Extension, Self::Created, Self::Modified, Self::Type, Self::Size,
    ];

    pub(super) const fn command_name(self) -> &'static str {
        match self {
            Self::Name => "Sortuj według nazwy",
            Self::Extension => "Sortuj według rozszerzenia",
            Self::Created => "Sortuj według daty utworzenia",
            Self::Modified => "Sortuj według daty modyfikacji",
            Self::Type => "Sortuj według typu pliku",
            Self::Size => "Sortuj według rozmiaru",
        }
    }

    pub(super) fn criterion(self) -> &'static str {
        self.command_name().strip_prefix("Sortuj ").unwrap_or(self.command_name())
    }

    pub(super) const fn toggle_menu_id(self) -> u16 {
        IDM_SORT_TOGGLE_FIRST + self as u16
    }

    pub(super) const fn direction_menu_id(self, descending: bool) -> u16 {
        let first = match self {
            Self::Extension => IDM_SORT_EXTENSION,
            _ => IDM_SORT_FIRST + 2 * self as u16,
        };
        first + descending as u16
    }

    pub(super) fn from_direction_menu_id(id: u16) -> Option<(Self, bool)> {
        Self::BY_ID.into_iter().find_map(|by| {
            [false, true].into_iter().find(|&descending| by.direction_menu_id(descending) == id)
                .map(|descending| (by, descending))
        })
    }

    pub(super) const fn from_index(index: usize) -> Option<Self> {
        if index < Self::BY_ID.len() { Some(Self::BY_ID[index]) } else { None }
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
#[serde(default)]
pub(super) struct PanelSort {
    pub(super) by: SortBy,
    pub(super) descending: bool,
    pub(super) folders_first: bool,
}

impl Default for PanelSort {
    fn default() -> Self {
        Self {
            by: SortBy::Name,
            descending: false,
            folders_first: true,
        }
    }
}

impl PanelSort {
    pub(super) fn cycle(self, by: SortBy) -> Self {
        Self { by, descending: self.by == by && !self.descending, ..self }
    }

    pub(super) fn direction_label(descending: bool) -> &'static str {
        if descending { "Malejąco" } else { "Rosnąco" }
    }

    pub(super) fn apply(self, entries: &mut [PanelEntry]) {
        match self.by {
            SortBy::Name => self.sort(entries, |_| Some(())),
            SortBy::Created => self.sort(entries, |entry| entry.created_label.clone()),
            SortBy::Modified => self.sort(entries, |entry| entry.modified_label.clone()),
            SortBy::Type => self.sort(entries, |entry| entry.type_label.clone()),
            SortBy::Size => self.sort(entries, |entry| entry.size_bytes),
            SortBy::Extension => self.sort(entries, |entry| {
                if entry.kind == EntryKind::File {
                    Path::new(&entry.name).extension().and_then(|extension| extension.to_str())
                        .map(str::to_lowercase)
                } else {
                    None
                }
            }),
        }
    }

    fn sort<K: Ord>(self, entries: &mut [PanelEntry], key: impl Fn(&PanelEntry) -> Option<K>) {
        let keys = |entry: &PanelEntry| {
            let primary = key(entry);
            let group = self.folders_first && entry.kind != EntryKind::Directory;
            (
                (group, primary.is_none()),
                (primary, name_key(&entry.name)),
            )
        };
        if self.descending {
            entries.sort_by_cached_key(|entry| {
                let (group, value) = keys(entry);
                (group, Reverse(value))
            });
        } else {
            entries.sort_by_cached_key(keys);
        }
    }
}

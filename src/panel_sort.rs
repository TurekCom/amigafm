use std::cmp::Reverse;
use std::time::SystemTime;

use serde::{Deserialize, Serialize};

use super::{EntryKind, PanelEntry};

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

#[derive(Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
pub(super) enum SortBy {
    #[default]
    Name,
    Created,
    Modified,
    Type,
    Size,
}

impl SortBy {
    pub(super) const MENU: [(Self, &'static str); 5] = [
        (Self::Name, "Sortowanie według nazwy"),
        (Self::Created, "Sortowanie według daty utworzenia"),
        (Self::Modified, "Sortowanie według daty modyfikacji"),
        (Self::Type, "Sortowanie według typu pliku"),
        (Self::Size, "Sortowanie według rozmiaru"),
    ];
}

#[derive(Clone, Copy, Serialize, Deserialize)]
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
    pub(super) fn apply(self, entries: &mut [PanelEntry]) {
        match self.by {
            SortBy::Name => self.sort(entries, |_| Some(())),
            SortBy::Created => self.sort(entries, |entry| entry.created_label.clone()),
            SortBy::Modified => self.sort(entries, |entry| entry.modified_label.clone()),
            SortBy::Type => self.sort(entries, |entry| entry.type_label.clone()),
            SortBy::Size => self.sort(entries, |entry| entry.size_bytes),
        }
    }

    fn sort<K: Ord>(self, entries: &mut [PanelEntry], key: impl Fn(&PanelEntry) -> Option<K>) {
        let keys = |entry: &PanelEntry| {
            let primary = key(entry);
            let group = self.folders_first && entry.kind != EntryKind::Directory;
            (
                (group, primary.is_none()),
                (primary, entry.name.to_lowercase()),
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

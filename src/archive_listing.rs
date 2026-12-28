use super::transfer_io::LocalPathState;
use super::{ArchiveListItem, ArchiveLocation, PanelLocation, archive_item_matches_selection, list_archive};
use std::io;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::{Arc, Mutex, PoisonError};

const MAX_ITEMS: usize = 100_000;

struct Listing {
    archive: PathBuf,
    state: LocalPathState,
    items: Arc<Vec<ArchiveListItem>>,
}

/// The last archive listing of a panel, kept only while the panel moves between
/// the folders of that archive. Changing or verifying archives never uses it.
#[derive(Clone, Default)]
pub(super) struct Cache {
    listing: Arc<Mutex<Option<Listing>>>,
    // Also known for archives too large or too complex to remember.
    encrypted: Arc<AtomicBool>,
}

impl Cache {
    fn current(&self, archive: &Path) -> Option<Arc<Vec<ArchiveListItem>>> {
        let state = LocalPathState::read(archive).ok()?;
        self.listing.lock().unwrap_or_else(PoisonError::into_inner).as_ref()
            .filter(|listing| listing.archive == archive && listing.state == state)
            .map(|listing| listing.items.clone())
    }

    pub(super) fn read(&self, path: &Path, cancel: &AtomicBool) -> io::Result<Arc<Vec<ArchiveListItem>>> {
        if let Some(items) = self.current(path) {
            return Ok(items);
        }
        let before = LocalPathState::read(path).ok().filter(LocalPathState::supports_undo);
        let (mut items, single_file) = list_archive(path, Some(cancel))?;
        self.encrypted.store(items.iter().any(|item| item.encrypted), Ordering::Relaxed);
        let keep = before.filter(|before| {
            single_file && items.len() <= MAX_ITEMS && LocalPathState::read(path).is_ok_and(|after| &after == before)
        });
        if keep.is_some() {
            items.iter_mut().for_each(|item| item.checksum = None);
            items.shrink_to_fit();
        }
        let items = Arc::new(items);
        *self.listing.lock().unwrap_or_else(PoisonError::into_inner) = keep.map(|state| Listing {
            archive: path.to_path_buf(),
            state,
            items: items.clone(),
        });
        Ok(items)
    }
}

#[derive(Default)]
pub(super) struct PanelListing {
    shown: Option<ArchiveLocation>,
    cache: Cache,
}

impl PanelListing {
    /// Loading the same folder again is a refresh, so it reads the archive anew.
    /// Leaving the archive releases its listing, also when a read is still running.
    pub(super) fn for_load(&mut self, location: &PanelLocation) -> Cache {
        let next = match location {
            PanelLocation::Archive(archive) => Some(archive.clone()),
            _ => None,
        };
        let moved_inside = self.shown.as_ref().zip(next.as_ref()).is_some_and(|(shown, next)| {
            shown.archive_path == next.archive_path && shown.inside_path != next.inside_path
        });
        if !moved_inside {
            self.cache = Cache::default();
        }
        self.shown = next;
        self.cache.clone()
    }

    pub(super) fn shown_archive(&self) -> Option<PathBuf> {
        self.shown.as_ref().map(|archive| archive.archive_path.clone())
    }

    /// The remembered listing of an unchanged archive, without starting 7-Zip.
    pub(super) fn current(&self, archive: &Path) -> Option<Arc<Vec<ArchiveListItem>>> {
        self.cache.current(archive)
    }

    /// Whether these items, or any without a choice, need a password to be read.
    pub(super) fn is_encrypted(&self, archive: &Path, items: &[PathBuf]) -> bool {
        self.cache.encrypted.load(Ordering::Relaxed) && self.current(archive).is_none_or(|listing| {
            listing.iter().any(|item| item.encrypted && archive_item_matches_selection(&item.path, items))
        })
    }
}

/// Other volumes can change without changing the first file, and disk images can
/// refer to further files. Only ordinary archives in one file can be remembered.
pub(super) fn is_single_file(technical_listing: &str) -> bool {
    let header = technical_listing.split_once("\n----------").map_or("", |(header, _)| header);
    let mut known = false;
    for line in header.lines().map(str::trim_end) {
        match line.split_once(" = ") {
            Some(("Type", "zip" | "7z" | "Rar" | "Rar5" | "tar")) => known = true,
            Some(("Type", _)) | Some(("Multivolume", "+")) => return false,
            Some(("Volumes", count)) if count != "1" => return false,
            _ => {}
        }
    }
    known
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{archive_extract_counts, read_archive_entries, seven_zip_command, unique_temp_file_path};
    use std::fs;

    fn location(archive: &str, inside: &str) -> PanelLocation {
        PanelLocation::Archive(ArchiveLocation { archive_path: archive.into(), inside_path: inside.into() })
    }

    #[test]
    fn listing_is_shared_between_folders_but_not_with_a_refresh_or_another_place() {
        let mut panel = PanelListing::default();
        let same = |a: &Cache, b: &Cache| Arc::ptr_eq(&a.listing, &b.listing);
        let root = panel.for_load(&location("a.zip", ""));
        let folder = panel.for_load(&location("a.zip", "Album"));
        assert!(same(&root, &folder));
        let refreshed = panel.for_load(&location("a.zip", "Album"));
        assert!(!same(&folder, &refreshed));
        let other = panel.for_load(&location("b.zip", ""));
        assert!(!same(&refreshed, &other));
        panel.for_load(&PanelLocation::Drives);
        assert_eq!(Arc::strong_count(&other.listing), 1);
        assert!(!same(&other, &panel.for_load(&location("b.zip", "Album"))));
    }

    #[test]
    fn only_ordinary_archives_in_one_file_are_remembered() {
        let listing = |header: &str| format!("\n--\nPath = a\n{header}\n\n----------\nPath = b\nType = Split\n");
        for header in ["Type = zip", "Type = 7z\r", "Type = Rar5\nMultivolume = -\nVolumes = 1"] {
            assert!(is_single_file(&listing(header)), "{header}");
        }
        for header in [
            "Type = Split\nVolumes = 3\n----\nPath = a.zip\n--\nType = zip",
            "Type = Rar\nMultivolume = +\nVolumes = 1",
            "Type = zip\nVolumes = 2",
            "Type = VHD",
            "Comment = brak",
        ] {
            assert!(!is_single_file(&listing(header)), "{header}");
        }
        assert!(!is_single_file("Type = zip"));
    }

    #[test]
    #[ignore = "wymaga 7-Zip"]
    fn archive_is_listed_once_until_the_file_changes() {
        let root = unique_temp_file_path("AmigaFmTests", "archive-listing").unwrap();
        let album = root.join("source").join("Płyta").join("CD 1");
        fs::create_dir_all(&album).unwrap();
        fs::write(album.join("Żółć.mp3"), b"one").unwrap();
        fs::write(root.join("source").join("spis.txt"), vec![b'a'; 100_000]).unwrap();
        let canceled = AtomicBool::new(false);
        let build = |kind: &str, options: &[&str], name: &str| {
            let output = seven_zip_command().unwrap().current_dir(root.join("source"))
                .args(["a", kind, "-mx=0"]).args(options).arg("--").arg(root.join(name)).arg(".").output().unwrap();
            assert!(output.status.success(), "{output:?}");
        };
        for (kind, name) in [("-tzip", "a.zip"), ("-t7z", "a.7z"), ("-ttar", "a.tar")] {
            build(kind, &[], name);
            let path = root.join(name);
            let at = |inside: &str| ArchiveLocation { archive_path: path.clone(), inside_path: inside.into() };
            let names = |cache: &Cache, inside: &str| {
                let mut names: Vec<_> = read_archive_entries(&at(inside), cache, &canceled).unwrap()
                    .into_iter().map(|row| row.name).collect();
                names.sort();
                names
            };
            let cache = Cache::default();
            assert_eq!(names(&cache, ""), ["Płyta", "spis.txt"], "{name}");
            let first = cache.current(&path).expect(name);
            assert_eq!(archive_extract_counts(&first, &[PathBuf::from("Płyta")]).files, 1);
            assert_eq!(names(&cache, "Płyta"), ["CD 1"]);
            assert_eq!(names(&cache, "Płyta/CD 1"), ["Żółć.mp3"]);
            assert!(Arc::ptr_eq(&first, &cache.current(&path).unwrap()), "{name}");

            fs::write(album.join("Nowy.mp3"), b"two").unwrap();
            build(kind, &[], name);
            assert!(cache.current(&path).is_none());
            assert_eq!(names(&cache, "Płyta/CD 1"), ["Nowy.mp3", "Żółć.mp3"], "{name}");
            fs::remove_file(album.join("Nowy.mp3")).unwrap();
            fs::remove_file(&path).unwrap();
            assert!(read_archive_entries(&at(""), &cache, &canceled).is_err());
        }

        // Neither split archives nor failed reads stay in memory.
        build("-tzip", &["-v40k"], "split.zip");
        let split = ArchiveLocation::root(root.join("split.zip.001"));
        let cache = Cache::default();
        assert!(read_archive_entries(&split, &cache, &canceled).unwrap().iter().any(|row| row.name == "spis.txt"));
        assert!(cache.current(&split.archive_path).is_none());
        build("-t7z", &["-psecret", "-mhe=on"], "secret.7z");
        let secret = ArchiveLocation::root(root.join("secret.7z"));
        assert!(read_archive_entries(&secret, &cache, &canceled).is_err());
        assert!(cache.current(&secret.archive_path).is_none());
        build("-tzip", &[], "last.zip");
        let last = ArchiveLocation::root(root.join("last.zip"));
        assert_eq!(read_archive_entries(&last, &cache, &AtomicBool::new(true)).err().unwrap().kind(),
            io::ErrorKind::Interrupted);
        fs::remove_dir_all(root).unwrap();
    }
}

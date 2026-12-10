use crate::{
    ext4_overlay::{LockedDisk, Overlay, ReadView},
    partition_reader::{PartitionImage, component},
    partitions::Partition,
};
use fs_ext4::{block_io::BlockDevice, fs::Filesystem};
use sha2::{Digest, Sha256};
use std::{
    fs::{self, OpenOptions},
    io::{self, Read},
    os::windows::fs::{MetadataExt, OpenOptionsExt},
    path::{Component, Path, PathBuf, Prefix},
    sync::{
        Arc, Mutex,
        atomic::{AtomicBool, Ordering},
    },
};
use windows_sys::Win32::Storage::FileSystem::{
    FILE_ATTRIBUTE_REPARSE_POINT, FILE_FLAG_BACKUP_SEMANTICS, FILE_FLAG_OPEN_REPARSE_POINT,
    FILE_SHARE_READ,
};

pub enum Add {
    Folder(String),
    Copy(Vec<PathBuf>),
}

fn cancel(flag: &AtomicBool) -> io::Result<()> {
    if flag.load(Ordering::Relaxed) {
        Err(io::ErrorKind::Interrupted.into())
    } else {
        Ok(())
    }
}

pub fn execute(p: &Partition, path: &[u8], request: &Add, stop: &AtomicBool) -> io::Result<()> {
    cancel(stop)?;
    let dev = Arc::new(LockedDisk(Mutex::new(PartitionImage::exclusive_for_write(
        p,
    )?)));
    let changes = prepare(dev, path, request, stop)?;
    cancel(stop)?;
    // Do not interrupt a sequence of journal records and durability barriers after publication starts.
    changes.commit().map_err(|e| io::Error::other(format!("Błąd podczas zatwierdzania zapisu: {e}. Nie ponawiaj operacji przed sprawdzeniem partycji w Linuksie.")))
}

pub fn supported(sb: &[u8]) -> bool {
    if sb.len() < 1024 {
        return false;
    }
    let u32at = |i| u32::from_le_bytes(sb[i..i + 4].try_into().unwrap());
    let (compat, incompat, ro) = (u32at(92), u32at(96), u32at(100));
    sb[56..58] == [0x53, 0xef]
        && sb[58..60] == [1, 0]
        && u32at(24) == 2
        && compat & 4 != 0
        && compat & !0x3c == 0
        && incompat & 0x42 == 0x42
        && incompat & !0x22c2 == 0
        && ro & 0x400 != 0
        && ro & !0x47b == 0
        && u32at(224) != 0
        && u32at(228) == 0
        && u32at(232) == 0
}

fn ext_dir(vol: &ext4_view::Ext4, path: &[u8]) -> io::Result<Vec<Vec<u8>>> {
    let mut names = Vec::new();
    for r in vol.read_dir(path).map_err(io::Error::other)? {
        let e = r.map_err(io::Error::other)?;
        if names.len() >= 100_000 {
            return Err(io::Error::other(
                "Zbyt wiele elementów w katalogu docelowym.",
            ));
        }
        names.push(e.file_name().as_ref().to_vec());
    }
    names.sort();
    Ok(names)
}

fn prepare(
    dev: Arc<dyn BlockDevice>,
    path: &[u8],
    request: &Add,
    stop: &AtomicBool,
) -> io::Result<Overlay> {
    let mut sb = [0; 1024];
    dev.read_at(1024, &mut sb).map_err(io::Error::other)?;
    if !supported(&sb) {
        return Err(io::Error::other(
            "Zapis wymaga czystego ext4 z obsługiwanymi cechami, wewnętrznym dziennikiem i blokami 4 KiB. Nie naprawiano ani nie modyfikowano partycji.",
        ));
    }
    if !path.starts_with(b"/") || path.len() > 4096 {
        return Err(io::Error::other("Nieprawidłowa ścieżka docelowa."));
    }
    let before =
        ext4_view::Ext4::load(Box::new(ReadView(dev.clone()))).map_err(io::Error::other)?;
    let mut original_names = ext_dir(&before, path)?;
    drop(before);
    let low = u32::from_le_bytes(sb[4..8].try_into().unwrap()) as u64;
    let high = if sb[96] & 0x80 != 0 {
        u32::from_le_bytes(sb[336..340].try_into().unwrap()) as u64
    } else {
        0
    };
    let fs_len = (low | high << 32)
        .checked_mul(4096)
        .ok_or_else(|| io::Error::other("Nieprawidłowy rozmiar ext4."))?;
    let stage = Arc::new(Overlay::new(dev, fs_len)?);
    let fs = Filesystem::mount(stage.clone()).map_err(io::Error::other)?;
    if fs_ext4::journal_writer::JournalWriter::open(&fs)
        .map_err(io::Error::other)?
        .is_none()
    {
        return Err(io::Error::other("Brak obsługiwanego dziennika zapisu."));
    }
    let mut parent = 2u32;
    for s in path[1..].split(|b| *b == b'/').filter(|s| !s.is_empty()) {
        if s == b"." || s == b".." || s.contains(&0) {
            return Err(io::Error::other("Niedozwolony składnik ścieżki."));
        }
        parent = fs.lookup_at(parent, s).map_err(io::Error::other)?;
        if !fs.stat_ino(parent).map_err(io::Error::other)?.is_dir() {
            return Err(io::Error::other("Cel nie jest zwykłym katalogiem."));
        }
    }
    let dir = fs.stat_ino(parent).map_err(io::Error::other)?;
    if dir.flags & 0x10 != 0 {
        return Err(io::Error::other("Katalog docelowy jest niezmienny."));
    }
    let mut job = Import {
        fs: &fs,
        stop,
        uid: dir.uid,
        gid: dir.gid,
        manifest: Vec::new(),
        buffer: vec![0; 128 * 1024],
    };
    match request {
        Add::Folder(s) => {
            let name = safe_name(s)?;
            job.create(parent, name, true)?;
            job.manifest.push((join(path, name), None));
            original_names.push(name.to_vec());
        }
        Add::Copy(files) => {
            if files.is_empty() {
                return Err(io::Error::other("Brak plików do wklejenia."));
            }
            for file in files {
                if !valid_source(file) {
                    return Err(io::Error::other(
                        "Źródło musi być zwykłym plikiem lub katalogiem na dysku albo udziale.",
                    ));
                }
                original_names.push(job.copy(parent, path, file, 0)?);
            }
        }
    }
    let manifest = std::mem::take(&mut job.manifest);
    drop(job);
    fs.flush().map_err(io::Error::other)?;
    drop(fs);
    cancel(stop)?;
    let after =
        ext4_view::Ext4::load(Box::new(ReadView(stage.clone()))).map_err(io::Error::other)?;
    original_names.sort();
    if ext_dir(&after, path)? != original_names {
        return Err(io::Error::other(
            "Weryfikacja zmian w katalogu nie powiodła się. Nie zapisano zmian.",
        ));
    }
    let mut buf = vec![0; 256 * 1024];
    for (name, digest) in manifest {
        cancel(stop)?;
        let meta = after
            .symlink_metadata(name.as_slice())
            .map_err(io::Error::other)?;
        if let Some(expected) = digest {
            if !meta.file_type().is_regular_file() {
                return Err(io::Error::other(
                    "Niepoprawny typ pliku w przygotowanej kopii.",
                ));
            }
            let mut input = after.open(name.as_slice()).map_err(io::Error::other)?;
            let mut sha = Sha256::new();
            loop {
                cancel(stop)?;
                let n = input.read(&mut buf)?;
                if n == 0 {
                    break;
                }
                sha.update(&buf[..n]);
            }
            if <[u8; 32]>::from(sha.finalize()) != expected {
                return Err(io::Error::other(
                    "Weryfikacja danych nie powiodła się. Nie zapisano zmian.",
                ));
            }
        } else if !meta.file_type().is_dir() {
            return Err(io::Error::other("Weryfikacja katalogu nie powiodła się."));
        }
    }
    drop(after);
    Arc::try_unwrap(stage).map_err(|_| io::Error::other("Nie zamknięto widoku testowego operacji."))
}

fn join(parent: &[u8], name: &[u8]) -> Vec<u8> {
    let mut path = parent.to_vec();
    if !path.ends_with(b"/") {
        path.push(b'/');
    }
    path.extend(name);
    path
}
fn safe_name(s: &str) -> io::Result<&[u8]> {
    component(s)?;
    if s.len() > 255 {
        return Err(io::Error::other("Nazwa jest za długa dla ext4."));
    }
    Ok(s.as_bytes())
}
fn valid_source(path: &Path) -> bool {
    path.is_absolute()
        && matches!(path.components().next(), Some(Component::Prefix(p)) if matches!(p.kind(), Prefix::Disk(_) | Prefix::VerbatimDisk(_) | Prefix::UNC(_,_) | Prefix::VerbatimUNC(_,_)))
        && path.file_name().is_some()
}

struct Import<'a> {
    fs: &'a Filesystem,
    stop: &'a AtomicBool,
    uid: u32,
    gid: u32,
    manifest: Vec<(Vec<u8>, Option<[u8; 32]>)>,
    buffer: Vec<u8>,
}

impl Import<'_> {
    fn create(&self, parent: u32, name: &[u8], dir: bool) -> io::Result<u32> {
        cancel(self.stop)?;
        match self.fs.lookup_at(parent, name) {
            Ok(_) => {
                return Err(io::Error::new(
                    io::ErrorKind::AlreadyExists,
                    format!(
                        "Element „{}” już istnieje. Niczego nie nadpisano.",
                        String::from_utf8_lossy(name)
                    ),
                ));
            }
            Err(fs_ext4::error::Error::NotFound) => (),
            Err(e) => return Err(io::Error::other(e)),
        }
        let ino = if dir {
            self.fs.apply_mkdir_at(parent, name, 0o700)
        } else {
            self.fs.apply_create_at(parent, name, 0o600)
        }
        .map_err(io::Error::other)?;
        self.fs
            .apply_chown_ino(ino, self.uid, self.gid)
            .map_err(io::Error::other)?;
        Ok(ino)
    }

    fn copy(&mut self, parent: u32, base: &[u8], path: &Path, depth: usize) -> io::Result<Vec<u8>> {
        cancel(self.stop)?;
        let name = safe_name(
            path.file_name()
                .and_then(|s| s.to_str())
                .ok_or_else(|| io::Error::other("Brak poprawnej nazwy źródła."))?,
        )?;
        let key = join(base, name);
        if depth > 64 || key.len() > 4096 || self.manifest.len() >= 100_000 {
            return Err(io::Error::other(
                "Przekroczono limit rozmiaru drzewa katalogów.",
            ));
        }
        let m = fs::symlink_metadata(path)?;
        if m.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 || !(m.is_dir() || m.is_file()) {
            return Err(io::Error::other(format!(
                "Nie skopiowano dowiązania ani obiektu specjalnego: {}",
                path.display()
            )));
        }
        let ino = self.create(parent, name, m.is_dir())?;
        if m.is_dir() {
            let hold = OpenOptions::new()
                .read(true)
                .share_mode(FILE_SHARE_READ)
                .custom_flags(FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS)
                .open(path)?;
            let checked = hold.metadata()?;
            if !checked.is_dir() || checked.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 {
                return Err(io::Error::other("Katalog źródłowy zmienił się."));
            }
            if depth == 0
                && std::env::temp_dir()
                    .canonicalize()?
                    .starts_with(path.canonicalize()?)
            {
                return Err(io::Error::other(
                    "Katalog źródłowy obejmuje katalog tymczasowy operacji.",
                ));
            }
            self.manifest.push((key.clone(), None));
            for entry in fs::read_dir(path)? {
                self.copy(ino, &key, &entry?.path(), depth + 1)?;
            }
        } else {
            let mut file = OpenOptions::new()
                .read(true)
                .share_mode(FILE_SHARE_READ)
                .custom_flags(FILE_FLAG_OPEN_REPARSE_POINT)
                .open(path)?;
            let m = file.metadata()?;
            if !m.is_file() || m.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 {
                return Err(io::Error::other("Plik źródłowy zmienił się."));
            }
            let mut pos = 0;
            let mut sha = Sha256::new();
            loop {
                cancel(self.stop)?;
                let n = file.read(&mut self.buffer)?;
                if n == 0 {
                    break;
                }
                self.fs
                    .apply_pwrite_ino(ino, pos, &self.buffer[..n])
                    .map_err(io::Error::other)?;
                pos += n as u64;
                sha.update(&self.buffer[..n]);
            }
            if pos != m.len() {
                return Err(io::Error::other("Rozmiar źródła zmienił się."));
            }
            self.manifest.push((key, Some(sha.finalize().into())));
        }
        Ok(name.to_vec())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use fs_ext4::block_io::FileDevice;
    use std::{fs::File, process::Command};

    #[test]
    fn write_gate_rejects_recovery_readonly_and_unknown_layouts() {
        let mut sb = [0; 1024];
        sb[56..60].copy_from_slice(&[0x53, 0xef, 1, 0]);
        for (off, value) in [(24, 2u32), (92, 0x3c), (96, 0x2c2), (100, 0x46b), (224, 8)] {
            sb[off..off + 4].copy_from_slice(&value.to_le_bytes());
        }
        assert!(supported(&sb));
        for (off, bit) in [
            (58, 2),
            (96, 4),
            (96, 1),
            (97, 1),
            (101, 0x10),
            (95, 0x80),
            (228, 1),
            (232, 1),
        ] {
            let mut bad = sb;
            bad[off] |= bit;
            assert!(!supported(&bad));
        }
        assert!(!valid_source(Path::new(r"\\.\PhysicalDrive0")));
        assert!(!valid_source(Path::new(
            r"\\?\GLOBALROOT\Device\Harddisk0\Partition5"
        )));
    }

    #[test]
    fn overlay_does_not_touch_the_backing_store_before_commit() {
        let work = tempfile::tempdir().unwrap();
        let path = work.path().join("test.array");
        fs::write(&path, [0x73; 8192 + 512]).unwrap();
        let dev = Arc::new(FileDevice::open_path_rw(&path).unwrap());
        let overlay = Overlay::new(dev, 8192).unwrap();
        overlay.write_at(4094, b"abcd").unwrap();
        overlay.flush().unwrap();
        overlay.write_at(4096, b"XY").unwrap();
        assert!(overlay.write_at(8191, b"ab").is_err());
        let mut buf = [0; 4];
        overlay.read_at(4094, &mut buf).unwrap();
        assert_eq!(&buf, b"abXY");
        assert_eq!(&fs::read(&path).unwrap()[4094..4098], &[0x73; 4]);
        overlay.commit().unwrap();
        let bytes = fs::read(&path).unwrap();
        assert_eq!(&bytes[4093..4099], b"sabXYs");
        assert_eq!(&bytes[8192..], &[0x73; 512]);
    }

    #[test]
    #[ignore = "optional, live READ-ONLY base; creates changes in a temporary overlay and never commits"]
    fn simulate_paste_on_readonly_ext4() {
        use inodex::image::DiskImage;
        struct ReadOnlyBase(Mutex<PartitionImage>);
        impl BlockDevice for ReadOnlyBase {
            fn size_bytes(&self) -> u64 {
                self.0.lock().unwrap().len()
            }
            fn read_at(&self, pos: u64, buf: &mut [u8]) -> fs_ext4::error::Result<()> {
                self.0
                    .lock()
                    .unwrap()
                    .read_exact_at(pos, buf)
                    .map_err(|e| io::Error::other(e).into())
            }
        }
        let guid = std::env::var("AMIGAFM_EXT4_TEST_GUID").unwrap();
        let p = crate::partitions::discover()
            .unwrap()
            .into_iter()
            .find(|p| p.guid.eq_ignore_ascii_case(&guid))
            .unwrap();
        let dev = Arc::new(ReadOnlyBase(Mutex::new(PartitionImage::open(&p).unwrap())));
        let scratch = tempfile::tempdir().unwrap();
        let source = scratch
            .path()
            .join(format!("amiga-fm-proba-{}.txt", std::process::id()));
        fs::write(&source, b"test overlay").unwrap();
        let stop = AtomicBool::new(false);
        for path in std::env::var("AMIGAFM_EXT4_TEST_PATHS").unwrap().split(';') {
            let stage = prepare(
                dev.clone(),
                path.as_bytes(),
                &Add::Copy(vec![source.clone()]),
                &stop,
            )
            .unwrap();
            drop(stage);
            println!("{path}: sprawdzono wklejenie wyłącznie w kopii zmian.");
        }
    }

    #[test]
    #[ignore = "requires AMIGAFM_E2TOOLS (desktop e2fsprogs). Only the newly-created regular fixture is formatted"]
    fn ext4_create_copy_verified_by_e2fsck() {
        let work = tempfile::tempdir_in(std::env::current_dir().unwrap().join("target")).unwrap();
        let image = work.path().join("fixture.img");
        File::create_new(&image).unwrap().set_len(64 << 20).unwrap();
        let tool = std::env::var_os("AMIGAFM_E2TOOLS").unwrap();
        let run = |program: &str, args: &[&str]| {
            let r = Command::new(&tool)
                .arg(format!("--unpin-program={program}"))
                .args(args)
                .arg(&image)
                .output()
                .unwrap();
            assert!(
                r.status.success(),
                "{} {}",
                String::from_utf8_lossy(&r.stdout),
                String::from_utf8_lossy(&r.stderr)
            );
        };
        run(
            "mke2fs",
            &[
                "-q",
                "-t",
                "ext4",
                "-F",
                "-b",
                "4096",
                "-O",
                "none,has_journal,ext_attr,resize_inode,dir_index,filetype,extent,64bit,flex_bg,sparse_super,large_file,huge_file,dir_nlink,extra_isize,metadata_csum",
            ],
        );
        let stop = AtomicBool::new(false);
        let dev = Arc::new(FileDevice::open_path_rw(&image).unwrap());
        let root = b"/";
        prepare(dev.clone(), root, &Add::Folder("nowy".into()), &stop)
            .unwrap()
            .commit()
            .unwrap();
        let tree = work.path().join("dane");
        fs::create_dir(&tree).unwrap();
        let payload = (0..400_123).map(|i| (i % 251) as u8).collect::<Vec<_>>();
        fs::write(tree.join("test.bin"), &payload).unwrap();
        let original = fs::read(&image).unwrap();
        assert!(
            prepare(
                dev.clone(),
                b"/nowy",
                &Add::Copy(vec![tree.clone(), tree.clone()]),
                &stop
            )
            .is_err()
        );
        assert_eq!(fs::read(&image).unwrap(), original);
        let staged = prepare(dev.clone(), b"/nowy", &Add::Copy(vec![tree.clone()]), &stop).unwrap();
        assert_eq!(fs::read(&image).unwrap(), original);
        staged.commit().unwrap();
        let after = ext4_view::Ext4::load(Box::new(ReadView(dev.clone()))).unwrap();
        assert_eq!(after.read("/nowy/dane/test.bin").unwrap(), payload);
        drop(after);
        let stop = AtomicBool::new(true);
        assert!(prepare(dev.clone(), root, &Add::Folder("stop".into()), &stop).is_err());
        drop(dev);
        run("e2fsck", &["-fn"]);
    }
}

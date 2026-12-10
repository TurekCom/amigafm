use crate::partitions::{Partition, Role};
use inodex::{
    filesystem::{DirEntry, FileKind, FileSystem},
    image::DiskImage,
};
use std::{
    collections::HashSet,
    fs::{self, File, OpenOptions},
    io::{self, Read, Seek, SeekFrom, Write},
    os::windows::{fs::OpenOptionsExt, io::AsRawHandle},
    path::Path,
    sync::atomic::{AtomicBool, Ordering},
};
use windows_sys::Win32::{
    Storage::FileSystem::{FILE_SHARE_READ, FILE_SHARE_WRITE, MoveFileExW},
    System::{
        IO::DeviceIoControl,
        Ioctl::{
            IOCTL_DISK_GET_PARTITION_INFO_EX, PARTITION_INFORMATION_EX, PARTITION_STYLE_GPT,
            PARTITION_STYLE_MBR,
        },
    },
};

const BLOCK: usize = 65536;
#[repr(align(65536))]
struct Aligned([u8; BLOCK]);

impl Aligned {
    fn buffer() -> Box<Self> {
        // Allocate on the heap: the MSVC stack need not support a 64 KiB-aligned temporary.
        unsafe { Box::<Self>::new_zeroed().assume_init() }
    }
}

pub(super) struct PartitionImage {
    file: File,
    size: u64,
    sector: u32,
    cache: Box<Aligned>,
    cached: Option<u64>,
}

fn matches_guid(expected: &str, id: windows_sys::core::GUID) -> bool {
    let key = format!(
        "{:08x}{:04x}{:04x}{:016x}",
        id.data1,
        id.data2,
        id.data3,
        u64::from_be_bytes(id.data4)
    );
    expected
        .trim_matches(['{', '}'])
        .replace('-', "")
        .eq_ignore_ascii_case(&key)
}

impl PartitionImage {
    pub(super) fn open(p: &Partition) -> io::Result<Self> {
        Self::open_mode(p, false)
    }

    pub(super) fn exclusive_for_write(p: &Partition) -> io::Result<Self> {
        Self::open_mode(&p.recheck_for_write()?, true)
    }

    fn open_mode(p: &Partition, write: bool) -> io::Result<Self> {
        if p.offline
            || matches!(p.role(), Role::NotFiles(_))
            || p.number == 0
            || p.size == 0
            || !(512..=65536).contains(&p.sector)
            || !p.sector.is_power_of_two()
            || !p.size.is_multiple_of(u64::from(p.sector))
        {
            return Err(io::Error::other(
                "Ta partycja nie jest dostępnym woluminem plików.",
            ));
        }
        let path = format!(
            r"\\?\GLOBALROOT\Device\Harddisk{}\Partition{}",
            p.disk, p.number
        );
        let file = OpenOptions::new().read(true).write(write).share_mode(FILE_SHARE_READ | FILE_SHARE_WRITE).open(path)
            .map_err(|e| if e.kind() == io::ErrorKind::PermissionDenied {
                io::Error::new(e.kind(), "Windows odmówił dostępu do urządzenia. Do dostępu bez sterownika mogą być potrzebne uprawnienia administratora.")
            } else { e })?;
        let mut info: PARTITION_INFORMATION_EX = unsafe { std::mem::zeroed() };
        let mut bytes = 0;
        if unsafe {
            DeviceIoControl(
                file.as_raw_handle(),
                IOCTL_DISK_GET_PARTITION_INFO_EX,
                std::ptr::null(),
                0,
                (&raw mut info).cast(),
                size_of_val(&info) as u32,
                &mut bytes,
                std::ptr::null_mut(),
            )
        } == 0
        {
            return Err(io::Error::last_os_error());
        }
        let identity = if info.PartitionStyle == PARTITION_STYLE_GPT {
            matches_guid(&p.guid, unsafe { info.Anonymous.Gpt.PartitionId })
        } else {
            info.PartitionStyle == PARTITION_STYLE_MBR
                && p.gpt.is_empty()
                && unsafe { u32::from(info.Anonymous.Mbr.PartitionType) == p.mbr }
        };
        if (bytes as usize) < size_of_val(&info)
            || !identity
            || info.PartitionNumber != p.number
            || u64::try_from(info.PartitionLength) != Ok(p.size)
            || u64::try_from(info.StartingOffset) != Ok(p.offset)
        {
            return Err(io::Error::other(
                "Układ dysku zmienił się. Wybierz partycję ponownie.",
            ));
        }
        if write {
            use windows_sys::Win32::System::Ioctl::{FSCTL_LOCK_VOLUME, IOCTL_DISK_IS_WRITABLE};
            if info.PartitionStyle != PARTITION_STYLE_GPT
                || !matches_guid(&p.gpt, unsafe { info.Anonymous.Gpt.PartitionType })
                || info.IsServicePartition != 0
                || unsafe { info.Anonymous.Gpt.Attributes as u64 }
                    & ((1u64 << 60) | (1u64 << 61) | 3)
                    != 0
            {
                return Err(io::Error::other(
                    "Windows chroni tę partycję. Nie włączono zapisu.",
                ));
            }
            for code in [IOCTL_DISK_IS_WRITABLE, FSCTL_LOCK_VOLUME] {
                if unsafe {
                    DeviceIoControl(
                        file.as_raw_handle(),
                        code,
                        std::ptr::null(),
                        0,
                        std::ptr::null_mut(),
                        0,
                        &mut bytes,
                        std::ptr::null_mut(),
                    )
                } == 0
                {
                    return Err(io::Error::other(format!(
                        "Brak wyłącznego dostępu do zapisu. Nie odłączano ani nie modyfikowano partycji: {}",
                        io::Error::last_os_error()
                    )));
                }
            }
        }
        Ok(Self {
            file,
            size: p.size,
            sector: p.sector,
            cache: Aligned::buffer(),
            cached: None,
        })
    }

    pub(super) fn write_page(&mut self, pos: u64, page: &[u8]) -> io::Result<()> {
        if page.len() != 4096
            || !pos.is_multiple_of(4096)
            || pos.checked_add(4096).is_none_or(|end| end > self.size)
        {
            return Err(io::Error::other(
                "Zapis poza wybraną partycją lub poza granicą bloku.",
            ));
        }
        self.cached = None;
        self.cache.0[..4096].copy_from_slice(page);
        self.file.seek(SeekFrom::Start(pos))?;
        self.file.write_all(&self.cache.0[..4096])
    }

    pub(super) fn flush(&self) -> io::Result<()> {
        self.file.sync_all()
    }
}

impl DiskImage for PartitionImage {
    fn sector_size(&self) -> u32 {
        self.sector
    }
    fn len(&self) -> u64 {
        self.size
    }
    fn read_at(&mut self, offset: u64, buf: &mut [u8]) -> inodex::Result<usize> {
        let count = self.size.saturating_sub(offset).min(buf.len() as u64) as usize;
        let mut done = 0;
        while done < count {
            let pos = offset + done as u64;
            let start = pos & !(BLOCK as u64 - 1);
            let len = (self.size - start).min(BLOCK as u64) as usize;
            if self.cached != Some(start) {
                self.cached = None;
                self.file.seek(SeekFrom::Start(start))?;
                self.file.read_exact(&mut self.cache.0[..len])?;
                self.cached = Some(start);
            }
            let i = (pos - start) as usize;
            let n = (count - done).min(len - i);
            buf[done..done + n].copy_from_slice(&self.cache.0[i..i + n]);
            done += n;
        }
        Ok(done)
    }
}

impl ext4_view::Ext4Read for PartitionImage {
    fn read(
        &mut self,
        offset: u64,
        buf: &mut [u8],
    ) -> Result<(), Box<dyn std::error::Error + Send + Sync>> {
        self.read_exact_at(offset, buf).map_err(Into::into)
    }
}

fn filesystem(image: &mut dyn DiskImage) -> io::Result<FileSystem<'_>> {
    let mut sig = [0; 8];
    for (offset, marker, name) in [
        (0, b"LUKS\xba\xbe".as_slice(), "szyfrowanie LUKS"),
        (0, b"XFSB", "XFS"),
        (65536 + 64, b"_BHRfS_M", "Btrfs"),
        (1024, b"\x10\x20\xf5\xf2", "F2FS"),
    ] {
        if image
            .read_at(offset, &mut sig[..marker.len()])
            .map_err(io::Error::other)?
            == marker.len()
            && &sig[..marker.len()] == marker
        {
            return Err(io::Error::other(format!(
                "Rozpoznano {name}. Wbudowany czytnik nie obsługuje tego formatu. Otwórz wolumin przez zgodny sterownik lub już zamontowany system plików."
            )));
        }
    }
    FileSystem::open(image)
        .map_err(|e| io::Error::other(format!("Nie można otworzyć systemu plików do odczytu: {e}")))
}

#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub enum Key {
    Legacy(u64),
    Ext(Vec<u8>),
}

#[derive(Clone)]
pub struct Item {
    pub key: Key,
    pub name: String,
    pub kind: FileKind,
    pub size: u64,
    pub(super) raw_name: Option<Vec<u8>>,
}

impl From<DirEntry> for Item {
    fn from(e: DirEntry) -> Self {
        Self {
            key: Key::Legacy(e.id),
            name: e.name,
            kind: e.kind,
            size: e.size,
            raw_name: e.raw_name,
        }
    }
}

pub struct Listing {
    pub format: String,
    pub root: Key,
    pub entries: Vec<Item>,
    pub dirty: bool,
    pub writable_format: bool,
}

pub fn list(p: &Partition, key: Option<&Key>) -> io::Result<Listing> {
    let mut image = PartitionImage::open(p)?;
    let mut sb = [0; 1024];
    image
        .read_exact_at(1024, &mut sb)
        .map_err(io::Error::other)?;
    if sb[56..58] == [0x53, 0xef] && sb[96] & 0x40 != 0 {
        let path = match key {
            None => b"/".as_slice(),
            Some(Key::Ext(path)) => path,
            _ => return Err(changed()),
        };
        let vol = ext4_view::Ext4::load(Box::new(image)).map_err(io::Error::other)?;
        return Ok(Listing {
            format: "ext4".into(),
            root: Key::Ext(b"/".to_vec()),
            entries: ext_children(&vol, path)?,
            dirty: sb[96] & 4 != 0 || sb[58] != 1,
            writable_format: crate::partition_write::supported(&sb),
        });
    }
    let id = match key {
        None => None,
        Some(Key::Legacy(id)) => Some(*id),
        _ => return Err(changed()),
    };
    list_image(&mut image, id)
}

fn changed() -> io::Error {
    io::Error::other("Element na partycji zmienił się. Wczytaj katalog ponownie.")
}

fn ext_kind(t: ext4_view::FileType) -> FileKind {
    match t {
        ext4_view::FileType::Directory => FileKind::Directory,
        ext4_view::FileType::Regular => FileKind::File,
        ext4_view::FileType::Symlink => FileKind::Symlink,
        _ => FileKind::Other,
    }
}

fn ext_children(vol: &ext4_view::Ext4, path: &[u8]) -> io::Result<Vec<Item>> {
    let mut entries = Vec::new();
    for entry in vol.read_dir(path).map_err(io::Error::other)? {
        let e = entry.map_err(io::Error::other)?;
        let n = e.file_name();
        let raw: &[u8] = n.as_ref();
        if raw == b"." || raw == b".." {
            continue;
        }
        if entries.len() >= 100_000 {
            return Err(io::Error::other("Przekroczono limit pozycji katalogu."));
        }
        let m = e.metadata().map_err(io::Error::other)?;
        entries.push(Item {
            key: Key::Ext(e.path().as_ref().to_vec()),
            raw_name: Some(raw.to_vec()),
            name: String::from_utf8_lossy(raw).into_owned(),
            kind: ext_kind(m.file_type()),
            size: m.len(),
        });
    }
    entries.sort_by_cached_key(|e| (e.kind != FileKind::Directory, e.name.to_lowercase()));
    Ok(entries)
}

fn list_image(image: &mut dyn DiskImage, id: Option<u64>) -> io::Result<Listing> {
    let mut fs = filesystem(image)?;
    let root = fs.info().root_id;
    let dirty = fs.info().needs_journal_recovery;
    let format = format!("{:?}", fs.info().filesystem);
    let mut entries = fs.read_dir(id.unwrap_or(root)).map_err(io::Error::other)?;
    entries.retain(visible);
    entries.sort_by_cached_key(|e| (e.kind != FileKind::Directory, e.name.to_lowercase()));
    Ok(Listing {
        format,
        root: Key::Legacy(root),
        entries: entries.into_iter().map(Item::from).collect(),
        dirty,
        writable_format: false,
    })
}

fn visible(e: &DirEntry) -> bool {
    e.allocated && e.name != "." && e.name != ".."
}

pub(super) fn component(name: &str) -> io::Result<()> {
    let stem = name
        .split('.')
        .next()
        .unwrap_or("")
        .trim_end_matches(' ')
        .to_uppercase();
    let reserved = matches!(
        stem.as_str(),
        "CON" | "NUL" | "PRN" | "AUX" | "CONIN$" | "CONOUT$"
    ) || ["COM", "LPT"]
        .iter()
        .filter_map(|s| stem.strip_prefix(s))
        .any(|n| {
            matches!(
                n,
                "1" | "2" | "3" | "4" | "5" | "6" | "7" | "8" | "9" | "¹" | "²" | "³"
            )
        });
    if name.is_empty()
        || name.ends_with(['.', ' '])
        || name
            .chars()
            .any(|c| c.is_control() || r#"\/:*?"<>|"#.contains(c))
        || reserved
    {
        return Err(io::Error::other(format!(
            "Nazwy „{name}” nie można bezpiecznie zapisać w Windows."
        )));
    }
    Ok(())
}

fn check_cancel(cancel: &AtomicBool) -> io::Result<()> {
    if cancel.load(Ordering::Relaxed) {
        Err(io::ErrorKind::Interrupted.into())
    } else {
        Ok(())
    }
}

pub fn export(p: &Partition, entry: &Item, dest: &Path, cancel: &AtomicBool) -> io::Result<()> {
    let mut image = PartitionImage::open(p)?;
    match &entry.key {
        Key::Ext(_) => {
            let fs = ext4_view::Ext4::load(Box::new(image)).map_err(io::Error::other)?;
            export_staged(entry, dest, cancel, |path, copy| {
                copy.ext_node(&fs, entry, path)
            })
        }
        Key::Legacy(_) => export_image(&mut image, entry, dest, cancel),
    }
}

fn export_image(
    image: &mut dyn DiskImage,
    entry: &Item,
    dest: &Path,
    cancel: &AtomicBool,
) -> io::Result<()> {
    let mut fs = filesystem(image)?;
    export_staged(entry, dest, cancel, |path, copy| {
        copy.node(&mut fs, entry, path)
    })
}

fn export_staged(
    entry: &Item,
    dest: &Path,
    cancel: &AtomicBool,
    write: impl FnOnce(&Path, &mut CopyTree<'_>) -> io::Result<()>,
) -> io::Result<()> {
    check_cancel(cancel)?;
    component(&entry.name)?;
    let dest = dest.canonicalize()?;
    let final_path = dest.join(&entry.name);
    if final_path.try_exists()? {
        return Err(io::Error::new(
            io::ErrorKind::AlreadyExists,
            "Element o tej nazwie już istnieje w katalogu docelowym.",
        ));
    }
    let stage = tempfile::Builder::new()
        .prefix(".amigafm-")
        .tempdir_in(&dest)?;
    let path = stage.path().join("element");
    let mut copy = CopyTree {
        cancel,
        ancestors: HashSet::new(),
        buffer: vec![0; 256 * 1024],
    };
    write(&path, &mut copy)?;
    check_cancel(cancel)?;
    // Same-directory publication without REPLACE_EXISTING; never merge with an existing tree.
    if unsafe {
        MoveFileExW(
            super::path_wide(&path).as_ptr(),
            super::path_wide(&final_path).as_ptr(),
            0,
        )
    } == 0
    {
        return Err(io::Error::last_os_error());
    }
    Ok(())
}

struct CopyTree<'a> {
    cancel: &'a AtomicBool,
    ancestors: HashSet<u64>,
    buffer: Vec<u8>,
}

impl CopyTree<'_> {
    fn check_name(&self, entry: &Item) -> io::Result<()> {
        check_cancel(self.cancel)?;
        component(&entry.name)?;
        if entry
            .raw_name
            .as_ref()
            .is_some_and(|raw| raw != entry.name.as_bytes())
        {
            return Err(io::Error::other(
                "Nazwa elementu nie ma jednoznacznego odpowiednika w Windows.",
            ));
        }
        Ok(())
    }

    fn ext_node(&mut self, vol: &ext4_view::Ext4, entry: &Item, path: &Path) -> io::Result<()> {
        self.check_name(entry)?;
        let Key::Ext(key) = &entry.key else {
            return Err(changed());
        };
        let meta = vol
            .symlink_metadata(key.as_slice())
            .map_err(io::Error::other)?;
        if ext_kind(meta.file_type()) != entry.kind || meta.len() != entry.size {
            return Err(changed());
        }
        match entry.kind {
            FileKind::Directory => {
                if key.iter().filter(|&&b| b == b'/').count() > 64 {
                    return Err(io::Error::other("Zbyt głębokie drzewo katalogów."));
                }
                fs::create_dir(path)?;
                for child in ext_children(vol, key)? {
                    component(&child.name)?;
                    self.ext_node(vol, &child, &path.join(&child.name))?;
                }
            }
            FileKind::File => {
                let mut src = vol.open(key.as_slice()).map_err(io::Error::other)?;
                let mut out = File::create_new(path)?;
                let mut left = entry.size;
                while left != 0 {
                    check_cancel(self.cancel)?;
                    let len = left.min(self.buffer.len() as u64) as usize;
                    src.read_exact(&mut self.buffer[..len])?;
                    out.write_all(&self.buffer[..len])?;
                    left -= len as u64;
                }
                out.flush()?;
            }
            _ => {
                return Err(io::Error::other(format!(
                    "„{}” jest dowiązaniem lub plikiem specjalnym.",
                    entry.name
                )));
            }
        }
        Ok(())
    }

    fn node(&mut self, fs: &mut FileSystem<'_>, entry: &Item, path: &Path) -> io::Result<()> {
        self.check_name(entry)?;
        let Key::Legacy(id) = entry.key else {
            return Err(changed());
        };
        let meta = fs.metadata(id).map_err(io::Error::other)?;
        if !meta.allocated
            || meta.kind != entry.kind
            || (meta.kind == FileKind::File && meta.size != entry.size)
        {
            return Err(io::Error::other(
                "Element na partycji zmienił się. Wczytaj katalog ponownie.",
            ));
        }
        match meta.kind {
            FileKind::Directory => {
                if self.ancestors.len() >= 64 || !self.ancestors.insert(id) {
                    return Err(io::Error::other(
                        "Zbyt głębokie lub cykliczne drzewo katalogów.",
                    ));
                }
                fs::create_dir(path)?;
                for child in fs
                    .read_dir(id)
                    .map_err(io::Error::other)?
                    .into_iter()
                    .filter(visible)
                {
                    component(&child.name)?;
                    let target = path.join(&child.name);
                    self.node(fs, &Item::from(child), &target)?;
                }
                self.ancestors.remove(&id);
            }
            FileKind::File => {
                let mut out = File::create_new(path)?;
                let mut pos = 0;
                while pos < meta.size {
                    check_cancel(self.cancel)?;
                    let len = (meta.size - pos).min(self.buffer.len() as u64) as usize;
                    let n = fs
                        .read_file(id, None, pos, &mut self.buffer[..len])
                        .map_err(io::Error::other)?;
                    if n == 0 || n > len {
                        return Err(io::Error::from(io::ErrorKind::UnexpectedEof));
                    }
                    out.write_all(&self.buffer[..n])?;
                    pos += n as u64;
                }
                out.flush()?;
            }
            _ => {
                return Err(io::Error::other(format!(
                    "„{}” jest dowiązaniem lub plikiem specjalnym. Nie skopiowano elementu.",
                    entry.name
                )));
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use inodex::image::RawImage;

    #[test]
    #[ignore = "read-only diagnostic, set AMIGAFM_EXT4_TEST_GUID and AMIGAFM_EXT4_TEST_PATHS"]
    fn check_live_ext4_directories() {
        let guid = std::env::var("AMIGAFM_EXT4_TEST_GUID").unwrap();
        let p = crate::partitions::discover()
            .unwrap()
            .into_iter()
            .find(|p| p.guid.eq_ignore_ascii_case(&guid))
            .unwrap();
        let mut disk = PartitionImage::open(&p).unwrap();
        let mut sb = [0; 1024];
        disk.read_exact_at(1024, &mut sb).unwrap();
        println!(
            "state={:x} compat={:x} incompat={:x} ro_compat={:x}",
            u16::from_le_bytes(sb[58..60].try_into().unwrap()),
            u32::from_le_bytes(sb[92..96].try_into().unwrap()),
            u32::from_le_bytes(sb[96..100].try_into().unwrap()),
            u32::from_le_bytes(sb[100..104].try_into().unwrap())
        );
        let checked = ext4_view::Ext4::load(Box::new(disk)).unwrap();
        for path in std::env::var("AMIGAFM_EXT4_TEST_PATHS").unwrap().split(';') {
            let listing = list(&p, Some(&Key::Ext(path.as_bytes().to_vec()))).unwrap();
            let expected = checked
                .read_dir(path)
                .unwrap()
                .map(|r| {
                    r.map(|e| e.file_name().as_ref() != b"." && e.file_name().as_ref() != b"..")
                })
                .collect::<Result<Vec<_>, _>>()
                .unwrap();
            assert_eq!(
                listing.entries.len(),
                expected.iter().filter(|v| **v).count()
            );
            println!("{path}: {} pozycji", listing.entries.len());
        }
    }

    #[test]
    fn export_accepts_only_windows_filename_components() {
        for bad in [
            "",
            ".",
            "..",
            r"..\boot.ini",
            "../x",
            r"\device",
            "x:y",
            "aux.log",
            "cOnIn$",
            "COM¹",
            "lpT9.txt",
            "a.",
        ] {
            assert!(component(bad).is_err(), "{bad}");
        }
        for good in ["Linux.md", ".config", "moje notatki.txt", "COM10"] {
            component(good).unwrap();
        }
    }

    #[test]
    fn reads_are_bounded_and_unaligned_calls_cross_internal_blocks() {
        let mut f = tempfile::tempfile().unwrap();
        let expected = (0..BLOCK + 512)
            .map(|i| (i % 251) as u8)
            .collect::<Vec<_>>();
        f.write_all(&expected).unwrap();
        f.write_all(&[0x55; 512]).unwrap();
        let mut image = PartitionImage {
            file: f,
            sector: 512,
            size: expected.len() as u64,
            cached: None,
            cache: Aligned::buffer(),
        };
        let mut out = [0; 1024];
        let n = image.read_at(BLOCK as u64 - 17, &mut out).unwrap();
        assert_eq!(&out[..n], &expected[BLOCK - 17..]);
        assert_eq!(image.read_at(u64::MAX, &mut out).unwrap(), 0);
        assert_eq!(image.read_at(image.size, &mut out).unwrap(), 0);
        assert_eq!(image.read_at(1023, &mut out[..2]).unwrap(), 2);
        assert_eq!(&out[..2], &expected[1023..1025]);
    }

    #[test]
    #[ignore = "requires mke2fs; only formats a newly created regular file in the project's target directory"]
    fn ext4_image_roundtrip_and_no_clobber() {
        let work = tempfile::tempdir_in(std::env::current_dir().unwrap().join("target")).unwrap();
        let source = work.path().join("source");
        let folder = source.join("folder");
        fs::create_dir_all(&folder).unwrap();
        let bytes = (0..700_001).map(|i| (i % 251) as u8).collect::<Vec<_>>();
        fs::write(folder.join("dane.bin"), &bytes).unwrap();
        let imagepath = work.path().join("test.ext4");
        File::create_new(&imagepath)
            .unwrap()
            .set_len(32 << 20)
            .unwrap();
        let result = std::process::Command::new("mke2fs")
            .args(["-q", "-t", "ext4", "-F", "-d"])
            .arg(&source)
            .arg(&imagepath)
            .output()
            .unwrap();
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        let image_before = fs::read(&imagepath).unwrap();
        let mut image = RawImage::open(&imagepath).unwrap();
        let root = list_image(&mut image, None).unwrap();
        assert_eq!(root.format, "Ext4");
        let dir = root.entries.iter().find(|e| e.name == "folder").unwrap();
        let Key::Legacy(id) = dir.key else { panic!() };
        let listing = list_image(&mut image, Some(id)).unwrap();
        assert_eq!(listing.entries[0].name, "dane.bin");
        let dest = work.path().join("out");
        fs::create_dir(&dest).unwrap();
        let cancel = AtomicBool::new(true);
        assert_eq!(
            export_image(&mut image, dir, &dest, &cancel)
                .unwrap_err()
                .kind(),
            io::ErrorKind::Interrupted
        );
        cancel.store(false, Ordering::Relaxed);
        export_image(&mut image, dir, &dest, &cancel).unwrap();
        assert_eq!(fs::read(dest.join("folder/dane.bin")).unwrap(), bytes);
        assert_eq!(
            export_image(&mut image, dir, &dest, &cancel)
                .unwrap_err()
                .kind(),
            io::ErrorKind::AlreadyExists
        );
        assert_eq!(fs::read_dir(&dest).unwrap().count(), 1);
        assert_eq!(fs::read(&imagepath).unwrap(), image_before);
    }
}

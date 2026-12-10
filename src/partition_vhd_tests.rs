//! Opt-in Windows storage-stack test. The only attach/detach target is a temporary file.
use crate::{
    partition_write::{self, Add},
    partitions,
};
use std::{
    fs::{self, File, OpenOptions},
    io::{self, Read, Seek, SeekFrom, Write},
    path::Path,
    process::Command,
    sync::atomic::AtomicBool,
};

const DISK: u64 = 72 << 20;
const OFFSET: u64 = 1 << 20;
const EXT: u64 = 64 << 20;

fn crc32(bytes: &[u8]) -> u32 {
    let mut crc = !0u32;
    for &byte in bytes {
        crc ^= u32::from(byte);
        for _ in 0..8 {
            crc = (crc >> 1) ^ (0xedb88320 & 0u32.wrapping_sub(crc & 1));
        }
    }
    !crc
}

fn guid(g: windows::core::GUID) -> [u8; 16] {
    let mut out = [0; 16];
    out[..4].copy_from_slice(&g.data1.to_le_bytes());
    out[4..6].copy_from_slice(&g.data2.to_le_bytes());
    out[6..8].copy_from_slice(&g.data3.to_le_bytes());
    out[8..].copy_from_slice(&g.data4);
    out
}

fn fixture(vhd: &Path, image: &Path, partition_id: windows::core::GUID) {
    let id = guid(windows::core::GUID::new().unwrap());
    let mut f = File::create_new(vhd).unwrap();
    f.set_len(DISK + 512).unwrap();
    let last = DISK / 512 - 1;
    let mut mbr = [0; 512];
    mbr[450] = 0xee;
    mbr[454..458].copy_from_slice(&1u32.to_le_bytes());
    mbr[458..462].copy_from_slice(&(last as u32).to_le_bytes());
    mbr[510..].copy_from_slice(&[0x55, 0xaa]);
    f.write_all(&mbr).unwrap();
    let mut table = vec![0; 16384];
    table[..16].copy_from_slice(&guid(windows::core::GUID::from_u128(
        0x0fc63daf_8483_4772_8e79_3d69d8477de4,
    )));
    table[16..32].copy_from_slice(&guid(partition_id));
    table[32..40].copy_from_slice(&(OFFSET / 512).to_le_bytes());
    table[40..48].copy_from_slice(&((OFFSET + EXT) / 512 - 1).to_le_bytes());
    for (here, other, entries) in [(1, last, 2), (last, 1, last - 32)] {
        let mut h = [0; 512];
        h[..8].copy_from_slice(b"EFI PART");
        h[8..12].copy_from_slice(&0x10000u32.to_le_bytes());
        h[12..16].copy_from_slice(&92u32.to_le_bytes());
        for (off, v) in [
            (24, here),
            (32, other),
            (40, 34),
            (48, last - 33),
            (72, entries),
        ] {
            h[off..off + 8].copy_from_slice(&v.to_le_bytes());
        }
        h[56..72].copy_from_slice(&id);
        h[80..84].copy_from_slice(&128u32.to_le_bytes());
        h[84..88].copy_from_slice(&128u32.to_le_bytes());
        h[88..92].copy_from_slice(&crc32(&table).to_le_bytes());
        let checksum = crc32(&h[..92]);
        h[16..20].copy_from_slice(&checksum.to_le_bytes());
        f.seek(SeekFrom::Start(here * 512)).unwrap();
        f.write_all(&h).unwrap();
        f.seek(SeekFrom::Start(entries * 512)).unwrap();
        f.write_all(&table).unwrap();
    }
    f.seek(SeekFrom::Start(OFFSET)).unwrap();
    assert_eq!(
        io::copy(&mut File::open(image).unwrap(), &mut f).unwrap(),
        EXT
    );
    let mut foot = [0; 512];
    foot[..8].copy_from_slice(b"conectix");
    foot[8..12].copy_from_slice(&2u32.to_be_bytes());
    foot[12..16].copy_from_slice(&0x10000u32.to_be_bytes());
    foot[16..24].fill(0xff);
    foot[28..32].copy_from_slice(b"amfm");
    foot[32..36].copy_from_slice(&0x10000u32.to_be_bytes());
    foot[36..40].copy_from_slice(b"Wi2k");
    foot[40..48].copy_from_slice(&DISK.to_be_bytes());
    foot[48..56].copy_from_slice(&DISK.to_be_bytes());
    let tracks = DISK / 512 / 17;
    let heads = tracks.div_ceil(1024).max(4);
    foot[56..58].copy_from_slice(&((tracks / heads) as u16).to_be_bytes());
    foot[58] = heads as u8;
    foot[59] = 17;
    foot[60..64].copy_from_slice(&2u32.to_be_bytes());
    foot[68..84].copy_from_slice(&id);
    let sum = !foot.iter().map(|b| u32::from(*b)).sum::<u32>();
    foot[64..68].copy_from_slice(&sum.to_be_bytes());
    f.seek(SeekFrom::Start(DISK)).unwrap();
    f.write_all(&foot).unwrap();
    f.sync_all().unwrap();
}

fn storage(path: &Path, script: &str) -> io::Result<String> {
    let r = partitions::system_tool(r"WindowsPowerShell\v1.0\powershell.exe")?
        .env("AMIGAFM_EPHEMERAL_VHD", path)
        .args(["-NoProfile", "-NonInteractive", "-Command", script])
        .output()?;
    if !r.status.success() {
        return Err(io::Error::other(
            String::from_utf8_lossy(&r.stderr).into_owned(),
        ));
    }
    Ok(String::from_utf8_lossy(&r.stdout).trim().to_owned())
}
struct Attached<'a>(&'a Path);
impl Drop for Attached<'_> {
    fn drop(&mut self) {
        let _ = storage(
            self.0,
            "Dismount-DiskImage -ImagePath $env:AMIGAFM_EPHEMERAL_VHD -ErrorAction Stop",
        );
    }
}

#[test]
#[ignore = "administrator, explicit opt-in: attaches a unique temporary VHD; never select a host disk"]
fn exclusive_write_on_ephemeral_windows_vhd() {
    let work = tempfile::tempdir_in(std::env::current_dir().unwrap().join("target")).unwrap();
    let ext = work.path().join("test.ext4");
    let vhd = work.path().join("test.vhd");
    File::create_new(&ext).unwrap().set_len(EXT).unwrap();
    let tool = std::env::var_os("AMIGAFM_E2TOOLS").unwrap();
    let r=Command::new(&tool).args(["--unpin-program=mke2fs","-q","-t","ext4","-F","-b","4096","-O",
        "none,has_journal,ext_attr,resize_inode,dir_index,filetype,extent,64bit,flex_bg,sparse_super,large_file,huge_file,dir_nlink,extra_isize,metadata_csum"]).arg(&ext).output().unwrap();
    assert!(r.status.success(), "{}", String::from_utf8_lossy(&r.stderr));
    let uuid = windows::core::GUID::new().unwrap();
    fixture(&vhd, &ext, uuid);
    let attached = Attached(&vhd);
    let number: u32=storage(&vhd, "$ErrorActionPreference='Stop'; $d=Mount-DiskImage -ImagePath $env:AMIGAFM_EPHEMERAL_VHD -NoDriveLetter -Access ReadWrite -PassThru | Get-Disk; if ($d.IsSystem -or $d.IsBoot -or $d.Size -ne 75497472 -or $d.BusType -ne 'File Backed Virtual') { throw 'not the expected file-backed test disk' }; $d.Number").unwrap().parse().unwrap();
    assert_ne!(number, 0);
    let uuid = format!("{uuid:?}").trim_matches(['{', '}']).to_lowercase();
    let p = partitions::discover()
        .unwrap()
        .into_iter()
        .find(|p| {
            p.disk == number
                && p.number == 1
                && p.offset == OFFSET
                && p.size == EXT
                && p.guid.trim_matches(['{', '}']).eq_ignore_ascii_case(&uuid)
        })
        .expect("unique partition on attached VHD");
    let stop = AtomicBool::new(false);
    partition_write::execute(&p, b"/", &Add::Folder("utworzony".into()), &stop).unwrap();
    let file = work.path().join("plik.txt");
    fs::write(&file, b"test Amiga FM").unwrap();
    partition_write::execute(&p, b"/utworzony", &Add::Copy(vec![file]), &stop).unwrap();
    drop(attached);
    let mut disk = File::open(&vhd).unwrap();
    disk.seek(SeekFrom::Start(OFFSET)).unwrap();
    let mut updated = OpenOptions::new()
        .write(true)
        .truncate(true)
        .open(&ext)
        .unwrap();
    assert_eq!(io::copy(&mut disk.take(EXT), &mut updated).unwrap(), EXT);
    drop(updated);
    let fs = ext4_view::Ext4::load_from_path(&ext).unwrap();
    assert_eq!(fs.read("/utworzony/plik.txt").unwrap(), b"test Amiga FM");
    drop(fs);
    let r = Command::new(&tool)
        .args(["--unpin-program=e2fsck", "-fn"])
        .arg(&ext)
        .output()
        .unwrap();
    assert!(
        r.status.success(),
        "{} {}",
        String::from_utf8_lossy(&r.stdout),
        String::from_utf8_lossy(&r.stderr)
    );
}

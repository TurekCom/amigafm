use serde::Deserialize;
use std::ffi::OsString;
use std::io;
use std::os::windows::{ffi::OsStringExt, process::CommandExt};
use std::path::PathBuf;
use std::process::{Command, Output, Stdio};
use std::ptr::null_mut;
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::{Duration, Instant};
use windows_sys::Win32::Storage::FileSystem::{
    GetVolumeInformationW, GetVolumeNameForVolumeMountPointW,
};
use windows_sys::Win32::System::{
    SystemInformation::GetSystemDirectoryW, SystemServices::FILE_READ_ONLY_VOLUME,
};

pub const TITLE: &str = "Partycje dysków, także ukryte";

#[derive(Clone, Debug, PartialEq, Eq, Deserialize)]
pub struct Partition {
    pub disk: u32,
    pub number: u32,
    pub offset: u64,
    pub size: u64,
    pub sector: u32,
    pub guid: String,
    pub gpt: String,
    pub mbr: u32,
    pub hidden: bool,
    system: bool,
    #[serde(default)]
    boot: bool,
    pub offline: bool,
    readonly: bool,
    #[serde(default)]
    external_ext4: bool,
    paths: Vec<String>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Role {
    Data(&'static str),
    Protected(&'static str),
    NotFiles(&'static str),
    Unknown,
}

impl Partition {
    pub fn offline_write_candidate(&self) -> bool {
        self.role() == Role::Data("dane Linuksa")
            && !self.system
            && !self.boot
            && !self.offline
            && !self.readonly
            && !self.external_ext4
            && self.paths.is_empty()
            && !self.guid.trim().is_empty()
            && matches!(self.sector, 512 | 4096)
            && self.size.is_multiple_of(u64::from(self.sector))
    }

    pub fn recheck_for_write(&self) -> io::Result<Self> {
        if self.offline_write_candidate()
            && let Some(p) = discover()?.into_iter().find(|p| {
                p.offline_write_candidate()
                    && self.guid.eq_ignore_ascii_case(&p.guid)
                    && self.disk == p.disk
                    && self.number == p.number
                    && self.size == p.size
                    && self.offset == p.offset
                    && self.sector == p.sector
            })
        {
            return Ok(p);
        }
        Err(io::Error::other(
            "Zapis wymaga niezamontowanej, zapisywalnej partycji danych Linuksa. Stan lub położenie partycji mogło się zmienić.",
        ))
    }

    pub fn role(&self) -> Role {
        use Role::*;
        let gpt = self.gpt.trim_matches(['{', '}']).to_ascii_lowercase();
        let role = match gpt.as_str() {
            "c12a7328-f81f-11d2-ba4b-00a0c93ec93b" => Protected("EFI"),
            "de94bba4-06d1-4d40-a16a-bfd50179d6ac" => Protected("odzyskiwanie Windows"),
            "e3c9e316-0b5c-4db8-817d-f92df00215ae" => NotFiles("zarezerwowana przez Microsoft"),
            "21686148-6449-6e6f-744e-656564454649" => NotFiles("rozruch BIOS"),
            "0657fd6d-a4ab-43c4-84e5-0933c84b4f4f" => NotFiles("obszar wymiany Linux"),
            "e6d6d379-f507-44c2-a23c-238f2a3df928" => NotFiles("kontener LVM"),
            "a19d880f-05fc-4d3b-a006-743f0f84911e" => NotFiles("składnik RAID Linux"),
            "ca7d7ccb-63ed-4c53-861c-1742536059cc" => NotFiles("kontener LUKS"),
            "ebd0a0a2-b9e5-4433-87c0-68b6b72699c7" => Data("partycja danych"),
            "0fc63daf-8483-4772-8e79-3d69d8477de4"
            | "4f68bce3-e8cd-4db1-96e7-fbcaf984b709"
            | "933ac7e1-2eb4-4f13-b844-0e14e2aef915" => Data("dane Linuksa"),
            "48465300-0000-11aa-aa11-00306543ecac" | "7c3457ef-0000-11aa-aa11-00306543ecac" => {
                Data("dane macOS")
            }
            "516e7cb6-6ecf-11d6-8ff8-00022d09712b" | "516e7cba-6ecf-11d6-8ff8-00022d09712b" => {
                Data("dane FreeBSD")
            }
            "" => match self.mbr {
                0xef | 0x27 => Protected("partycja systemowa lub odzyskiwania"),
                0x05 | 0x0f | 0x85 | 0xee => NotFiles("kontener partycji"),
                0x01 | 0x04 | 0x06 | 0x07 | 0x0b | 0x0c | 0x0e | 0x83 | 0xaf => {
                    Data("partycja danych")
                }
                _ => Unknown,
            },
            _ => Unknown,
        };
        if self.system && matches!(role, Data(_) | Unknown) {
            Protected("partycja systemowa")
        } else {
            role
        }
    }

    pub fn label(&self) -> String {
        let kind = match self.role() {
            Role::Data(s) | Role::Protected(s) | Role::NotFiles(s) => s,
            Role::Unknown => "nieznany typ partycji",
        };
        let state = if self.offline {
            ", offline"
        } else if self.hidden {
            ", ukryta"
        } else {
            ""
        };
        format!(
            "Dysk {}, partycja {}, {}, {}{}",
            self.disk,
            self.number,
            kind,
            super::format_bytes(self.size),
            state
        )
    }

    pub fn native(&self) -> Option<NativeVolume> {
        if self.offline || !matches!(self.role(), Role::Data(_)) {
            return None;
        }
        let guid = self.paths.iter().find(|p| volume_root(p))?;
        let root = super::wide(guid);
        let mut flags = 0;
        let mut name = [0; 128];
        if unsafe {
            GetVolumeInformationW(
                root.as_ptr(),
                null_mut(),
                0,
                null_mut(),
                null_mut(),
                &mut flags,
                name.as_mut_ptr(),
                name.len() as u32,
            )
        } == 0
        {
            return None;
        }
        let fs = wide_string(&name);
        if fs.is_empty() || fs.eq_ignore_ascii_case("RAW") {
            return None;
        }
        let letter = self.paths.iter().find(|p| {
            let b = p.as_bytes();
            if b.len() != 3 || !b[0].is_ascii_alphabetic() || &b[1..] != b":\\" {
                return false;
            }
            let mut mapped = [0; 64];
            (unsafe {
                GetVolumeNameForVolumeMountPointW(
                    super::wide(p).as_ptr(),
                    mapped.as_mut_ptr(),
                    mapped.len() as u32,
                ) != 0
            }) && wide_string(&mapped).eq_ignore_ascii_case(guid)
        });
        Some(NativeVolume {
            path: PathBuf::from(letter.unwrap_or(guid)),
            fs,
            readonly: self.readonly || flags & FILE_READ_ONLY_VOLUME != 0,
        })
    }
}

pub struct NativeVolume {
    pub path: PathBuf,
    pub fs: String,
    pub readonly: bool,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) struct MountedExt {
    pub path: PathBuf,
    pub name: String,
    pub readonly: bool,
    serial: u32,
}

pub(super) fn mounted_ext_drives() -> Vec<MountedExt> {
    use windows_sys::Win32::Storage::FileSystem::{GetDriveTypeW, GetLogicalDrives};
    let drives = unsafe { GetLogicalDrives() };
    (0u8..26)
        .filter(|n| drives & (1 << n) != 0)
        .filter_map(|n| {
            let path = format!("{}:\\", char::from(b'A' + n));
            let root = super::wide(&path);
            if !matches!(unsafe { GetDriveTypeW(root.as_ptr()) }, 2 | 3 | 6) {
                return None;
            }
            let (mut label, mut fs) = ([0; 128], [0; 128]);
            let (mut serial, mut flags) = (0, 0);
            if unsafe {
                GetVolumeInformationW(
                    root.as_ptr(),
                    label.as_mut_ptr(),
                    label.len() as u32,
                    &mut serial,
                    null_mut(),
                    &mut flags,
                    fs.as_mut_ptr(),
                    fs.len() as u32,
                )
            } == 0
            {
                return None;
            }
            let fs = wide_string(&fs);
            if !["ext2", "ext3", "ext4", "WinFsp-ext4"]
                .iter()
                .any(|name| fs.eq_ignore_ascii_case(name))
            {
                return None;
            }
            Some(MountedExt {
                path: path.into(),
                name: wide_string(&label),
                readonly: flags & FILE_READ_ONLY_VOLUME != 0,
                serial,
            })
        })
        .collect()
}

pub(super) fn volume_root(s: &str) -> bool {
    let b = s.as_bytes();
    b.len() == 49
        && b[..11].eq_ignore_ascii_case(br"\\?\Volume{")
        && &b[47..] == b"}\\"
        && b[11..47].iter().enumerate().all(|(i, c)| {
            if [8, 13, 18, 23].contains(&i) {
                *c == b'-'
            } else {
                c.is_ascii_hexdigit()
            }
        })
}

fn wide_string(buf: &[u16]) -> String {
    String::from_utf16_lossy(&buf[..buf.iter().position(|v| *v == 0).unwrap_or(buf.len())])
}

pub(super) fn system_tool(relative: &str) -> io::Result<Command> {
    let mut buffer = [0; 32768];
    let len = unsafe { GetSystemDirectoryW(buffer.as_mut_ptr(), buffer.len() as u32) } as usize;
    if len == 0 || len >= buffer.len() {
        return Err(io::Error::last_os_error());
    }
    let path = PathBuf::from(OsString::from_wide(&buffer[..len])).join(relative);
    let mut command = Command::new(path);
    command.creation_flags(super::CREATE_NO_WINDOW_FLAG);
    Ok(command)
}

// Waking sleeping disks can take tens of seconds.
const DISCOVERY_TIMEOUT: Duration = Duration::from_secs(90);

fn output_within(command: &mut Command, limit: Duration) -> io::Result<Output> {
    let expired = AtomicBool::new(false);
    let start = Instant::now();
    super::run_cancelable_7z(command.stdout(Stdio::piped()).stderr(Stdio::piped()), &expired, None, |_| {
        expired.fetch_or(start.elapsed() >= limit, Ordering::Relaxed);
    })
    .map_err(|error| match error.kind() {
        io::ErrorKind::Interrupted => {
            io::Error::new(io::ErrorKind::TimedOut, "Windows zbyt długo nie zwracał listy partycji.")
        }
        _ => error,
    })
}

pub fn discover() -> io::Result<Vec<Partition>> {
    let mut command = system_tool(r"WindowsPowerShell\v1.0\powershell.exe")?;
    command.args([
            "-NoLogo",
            "-NoProfile",
            "-NonInteractive",
            "-Command",
            include_str!("partition_inventory.ps1"),
        ]);
    let result = output_within(&mut command, DISCOVERY_TIMEOUT)?;
    if !result.status.success() {
        return Err(io::Error::other(format!(
            "Windows nie zwrócił listy partycji. {}",
            String::from_utf8_lossy(&result.stderr).trim()
        )));
    }
    let mut records: Vec<Partition> = serde_json::from_slice(
        result
            .stdout
            .strip_prefix(&[0xef, 0xbb, 0xbf])
            .unwrap_or(&result.stdout),
    )?;
    records.sort_by_key(|r| (r.disk, r.number));
    Ok(records)
}

pub fn running_wsl() -> io::Result<Vec<(String, PathBuf)>> {
    let result = system_tool("wsl.exe")?
        .args(["--list", "--running", "--quiet"])
        .output()?;
    if !result.status.success() {
        return Err(io::Error::other("WSL nie jest dostępny."));
    }
    let bytes = &result.stdout;
    let output = if bytes.contains(&0) || bytes.starts_with(&[0xff, 0xfe]) {
        String::from_utf16_lossy(
            &bytes
                .chunks_exact(2)
                .map(|p| u16::from_le_bytes([p[0], p[1]]))
                .collect::<Vec<_>>(),
        )
    } else {
        String::from_utf8_lossy(bytes).into_owned()
    };
    Ok(output
        .trim_start_matches('\u{feff}')
        .lines()
        .map(str::trim)
        .filter(|s| {
            !s.is_empty()
                && !s.ends_with(['.', ' '])
                && !s
                    .chars()
                    .any(|c| c.is_control() || r#"\/:*?"<>|"#.contains(c))
        })
        .map(|s| {
            (
                s.to_owned(),
                PathBuf::from(format!(r"\\wsl.localhost\{s}\")),
            )
        })
        .collect())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn volume_names_cannot_contain_arbitrary_device_paths() {
        assert!(volume_root(
            r"\\?\Volume{01234567-89ab-cdef-0123-456789abcdef}\"
        ));
        for wrong in [
            r"\\.\PhysicalDrive2",
            r"\\?\GLOBALROOT\Device\Harddisk0\Partition3",
            r"C:\",
            r"\\?\Volume{00000000-0000-0000-0000-0000000000/z}\",
        ] {
            assert!(!volume_root(wrong));
        }
    }
    #[test]
    fn a_tool_that_does_not_answer_is_ended() {
        let start = Instant::now();
        let mut slow = system_tool("ping.exe").unwrap();
        let error = output_within(slow.args(["-n", "60", "127.0.0.1"]), Duration::from_millis(200)).unwrap_err();
        assert_eq!(error.kind(), io::ErrorKind::TimedOut);
        assert!(start.elapsed() < Duration::from_secs(30));
        let mut quick = system_tool("cmd.exe").unwrap();
        let output = output_within(quick.args(["/c", "echo ok"]), Duration::from_secs(60)).unwrap();
        assert_eq!(output.stdout, b"ok\r\n");
    }
    #[test]
    fn classification_does_not_infer_writability_from_hidden_or_from_gpt_alone() {
        let mut p: Partition = serde_json::from_str(r#"{"disk":0,"number":5,"offset":1048576,"size":65536,"sector":512,"guid":"","gpt":"{0FC63DAF-8483-4772-8E79-3D69D8477DE4}","mbr":0,"hidden":true,"system":false,"offline":false,"readonly":false,"paths":[]}"#).unwrap();
        assert!(matches!(p.role(), Role::Data(_)));
        assert!(p.native().is_none());
        p.guid = "{00000000-0000-0000-0000-000000000001}".into();
        assert!(p.offline_write_candidate());
        p.external_ext4 = true;
        assert!(!p.offline_write_candidate());
        p.external_ext4 = false;
        p.system = true;
        assert!(matches!(p.role(), Role::Protected(_)));
        p.system = false;
        for guid in [
            "c12a7328-f81f-11d2-ba4b-00a0c93ec93b",
            "de94bba4-06d1-4d40-a16a-bfd50179d6ac",
        ] {
            p.gpt = guid.into();
            assert!(matches!(p.role(), Role::Protected(_)));
            assert!(p.native().is_none());
        }
        p.gpt = "e3c9e316-0b5c-4db8-817d-f92df00215ae".into();
        assert!(matches!(p.role(), Role::NotFiles(_)));
        p.gpt = "unknown".into();
        assert!(matches!(p.role(), Role::Unknown));
    }

    #[test]
    #[ignore = "opt-in read-only partition inventory and root verification, no filenames printed"]
    fn inventory_of_this_host() {
        let list = discover().unwrap();
        for p in list {
            if let Some(v) = p.native() {
                println!("{}: {}, readonly={}", p.label(), v.fs, v.readonly);
            } else if p.role() == Role::Data("dane Linuksa") && !p.offline {
                match crate::partition_reader::list(&p, None) {
                    Ok(entries) => println!(
                        "{}: {}, {} elementów",
                        p.label(),
                        entries.format,
                        entries.entries.len()
                    ),
                    Err(e) => println!("{}: {e}", p.label()),
                }
            } else {
                println!("{}", p.label());
            }
        }
    }

    #[test]
    #[ignore = "live Windows driver; only creates and changes files in an isolated project target directory"]
    fn native_driver_file_roundtrip() {
        let dir = tempfile::tempdir_in(std::env::current_dir().unwrap().join("target")).unwrap();
        let (prefix, rest) = dir.path().to_str().unwrap().split_at(3);
        let native = discover()
            .unwrap()
            .iter()
            .filter_map(Partition::native)
            .find(|v| v.path.to_string_lossy().eq_ignore_ascii_case(prefix))
            .unwrap();
        assert!(!native.readonly);
        let path = native.path.join(rest);
        assert_eq!(
            path.canonicalize().unwrap(),
            dir.path().canonicalize().unwrap()
        );
        let a = path.join("amigafm-a");
        let b = path.join("amigafm-b");
        std::fs::write(&a, b"test").unwrap();
        std::fs::rename(a, &b).unwrap();
        assert_eq!(std::fs::read(&b).unwrap(), b"test");
        std::fs::remove_file(b).unwrap();
    }
}

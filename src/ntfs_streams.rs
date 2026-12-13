use std::ffi::OsString;
use std::fs::{File, OpenOptions};
use std::io::{self, Read, Write};
use std::os::windows::{ffi::OsStringExt, fs::OpenOptionsExt, io::AsRawHandle};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};

use windows_sys::Win32::Foundation::{
    ERROR_HANDLE_EOF, ERROR_INSUFFICIENT_BUFFER, ERROR_INVALID_FUNCTION, ERROR_INVALID_PARAMETER,
    ERROR_MORE_DATA, ERROR_NOT_SUPPORTED,
};
use windows_sys::Win32::Storage::FileSystem::{
    FILE_BASIC_INFO, FILE_SHARE_DELETE, FILE_SHARE_READ, FILE_STREAM_INFO, FileBasicInfo,
    FileStreamInfo, GetFileInformationByHandleEx,
};

#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) struct NamedStream {
    suffix: OsString,
    bytes: u64,
}

pub(super) fn lock_writes(
    base: &Path,
    streams: &[NamedStream],
    cancel: &AtomicBool,
    handles: &mut Vec<File>,
) -> io::Result<()> {
    for stream in streams {
        check_canceled(Some(cancel))?;
        // Share deletion so the file can be renamed and recycled while the stream stays open.
        let file = OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ | FILE_SHARE_DELETE)
            .open(stream.path(base))?;
        handles.push(file);
    }
    Ok(())
}

pub(super) fn inventory(file: &File) -> io::Result<Vec<NamedStream>> {
    let mut buffer = vec![0u64; 64];
    loop {
        let size = u32::try_from(std::mem::size_of_val(buffer.as_slice()))
            .map_err(|error| io::Error::new(io::ErrorKind::InvalidData, error))?;
        // A u64 buffer provides the alignment required by FILE_STREAM_INFO.
        if unsafe {
            GetFileInformationByHandleEx(
                file.as_raw_handle(),
                FileStreamInfo,
                buffer.as_mut_ptr().cast(),
                size,
            )
        } != 0
        {
            let bytes =
                unsafe { std::slice::from_raw_parts(buffer.as_ptr().cast::<u8>(), size as usize) };
            return parse_inventory(bytes);
        }
        let error = io::Error::last_os_error();
        match error.raw_os_error().map(|code| code as u32) {
            Some(
                ERROR_HANDLE_EOF
                | ERROR_INVALID_FUNCTION
                | ERROR_INVALID_PARAMETER
                | ERROR_NOT_SUPPORTED,
            ) => return Ok(Vec::new()),
            Some(ERROR_MORE_DATA | ERROR_INSUFFICIENT_BUFFER) => {
                if buffer.len() > u32::MAX as usize / (2 * size_of::<u64>()) {
                    return Err(io::Error::other(
                        "Lista strumieni przekracza rozmiar obsługiwany przez Windows",
                    ));
                }
                buffer
                    .try_reserve_exact(buffer.len())
                    .map_err(io::Error::other)?;
                buffer.resize(buffer.len() * 2, 0);
            }
            _ => return Err(error),
        }
    }
}

fn parse_inventory(mut data: &[u8]) -> io::Result<Vec<NamedStream>> {
    const HEADER: usize = std::mem::offset_of!(FILE_STREAM_INFO, StreamName);
    const DATA: &[u16] = &[
        b':' as u16,
        b'$' as u16,
        b'D' as u16,
        b'A' as u16,
        b'T' as u16,
        b'A' as u16,
    ];
    let invalid = || {
        io::Error::new(
            io::ErrorKind::InvalidData,
            "Windows zwrócił nieprawidłową listę strumieni pliku",
        )
    };
    let mut streams = Vec::new();
    loop {
        let head = data.get(..HEADER).ok_or_else(invalid)?;
        let next = u32::from_le_bytes(head[..4].try_into().unwrap()) as usize;
        let name_size = u32::from_le_bytes(head[4..8].try_into().unwrap()) as usize;
        let size = i64::from_le_bytes(head[8..16].try_into().unwrap());
        let record = if next == 0 {
            data
        } else {
            data.get(..next).ok_or_else(invalid)?
        };
        let name_bytes = record
            .get(HEADER..)
            .and_then(|bytes| bytes.get(..name_size))
            .ok_or_else(invalid)?;
        if name_size % 2 != 0 || size < 0 {
            return Err(invalid());
        }
        let name: Vec<_> = name_bytes
            .chunks_exact(2)
            .map(|p| u16::from_le_bytes([p[0], p[1]]))
            .collect();
        let basename = name
            .strip_prefix(&[b':' as u16])
            .and_then(|name| name.strip_suffix(DATA))
            .ok_or_else(invalid)?;
        let invalid_units = [0, u16::from(b'/'), u16::from(b':'), u16::from(b'\\')];
        if basename.iter().any(|unit| invalid_units.contains(unit)) {
            return Err(invalid());
        }
        if !basename.is_empty() {
            streams.push(NamedStream {
                suffix: OsString::from_wide(&name),
                bytes: size as u64,
            });
        }
        if next == 0 {
            break;
        }
        data = &data[next..];
    }
    streams.sort_unstable_by(|a, b| a.suffix.cmp(&b.suffix));
    if streams
        .windows(2)
        .any(|pair| pair[0].suffix == pair[1].suffix)
    {
        return Err(invalid());
    }
    Ok(streams)
}

pub(super) struct Snapshot {
    streams: Vec<NamedStream>,
    change_time: Option<i64>,
}

impl Snapshot {
    pub(super) fn capture(file: &File) -> io::Result<Self> {
        let streams = inventory(file)?;
        let change_time = (!streams.is_empty())
            .then(|| change_time(file))
            .transpose()?;
        Ok(Self {
            streams,
            change_time,
        })
    }

    pub(super) fn copy_to(
        &self,
        source: &Path,
        source_file: &File,
        staged: &Path,
        cancel: Option<&AtomicBool>,
    ) -> io::Result<()> {
        if self.streams.is_empty() {
            return self.verify_source(source_file);
        }
        let mut buffer = vec![0; 64 * 1024];
        for stream in &self.streams {
            check_canceled(cancel)?;
            let mut reader = File::open(stream.path(source))?;
            let mut writer = OpenOptions::new()
                .write(true)
                .create_new(true)
                .open(stream.path(staged))?;
            let mut copied = 0u64;
            loop {
                check_canceled(cancel)?;
                let bytes = reader.read(&mut buffer)?;
                if bytes == 0 {
                    break;
                }
                copied += bytes as u64;
                if copied > stream.bytes {
                    return Err(source_changed());
                }
                writer.write_all(&buffer[..bytes])?;
            }
            if copied != stream.bytes {
                return Err(source_changed());
            }
            writer.sync_all()?;
        }
        self.verify_source(source_file)
    }

    pub(super) fn verify_native_copy(&self, source: &File, staged: &File) -> io::Result<()> {
        self.verify_source(source)?;
        if inventory(staged)? != self.streams {
            return Err(io::Error::other(
                "Dysk docelowy nie zachował dodatkowych danych pliku. Wybierz inny folder, na przykład na dysku NTFS.",
            ));
        }
        Ok(())
    }

    pub(super) fn has_streams(&self) -> bool {
        !self.streams.is_empty()
    }

    pub(super) fn requires_consent(&self, limited: bool) -> io::Result<bool> {
        if !limited || self.streams.is_empty() {
            return Ok(false);
        }
        if matches!(self.streams.as_slice(), [one] if one.suffix.eq_ignore_ascii_case(":Zone.Identifier:$DATA")) {
            return Ok(true);
        }
        Err(io::Error::other("Dysk docelowy nie obsługuje dodatkowych danych tego pliku. Aby je zachować, wybierz folder na dysku NTFS."))
    }

    pub(super) fn verify_source(&self, file: &File) -> io::Result<()> {
        if inventory(file)? != self.streams {
            return Err(source_changed());
        }
        if let Some(before) = self.change_time
            && change_time(file)? != before
        {
            return Err(source_changed());
        }
        Ok(())
    }
}

fn change_time(file: &File) -> io::Result<i64> {
    let mut info: FILE_BASIC_INFO = unsafe { std::mem::zeroed() };
    if unsafe {
        GetFileInformationByHandleEx(
            file.as_raw_handle(),
            FileBasicInfo,
            (&mut info as *mut FILE_BASIC_INFO).cast(),
            std::mem::size_of::<FILE_BASIC_INFO>() as u32,
        )
    } == 0
    {
        return Err(io::Error::last_os_error());
    }
    Ok(info.ChangeTime)
}

fn check_canceled(cancel: Option<&AtomicBool>) -> io::Result<()> {
    if cancel.is_some_and(|flag| flag.load(Ordering::Acquire)) {
        Err(io::ErrorKind::Interrupted.into())
    } else {
        Ok(())
    }
}

fn source_changed() -> io::Error {
    io::Error::other("Źródło zmieniło się podczas kopiowania dodatkowych strumieni")
}

impl NamedStream {
    pub(super) fn path(&self, base: &Path) -> PathBuf {
        let mut path = base.as_os_str().to_os_string();
        path.push(&self.suffix);
        PathBuf::from(path)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_a_single_download_mark_can_be_omitted() {
        let zone = NamedStream { suffix: ":ZONE.Identifier:$DATA".into(), bytes: 89 };
        let other = NamedStream { suffix: ":Zone.Identifier.copy:$DATA".into(), bytes: 89 };
        let mut snapshot = Snapshot { streams: vec![], change_time: None };
        assert!(!snapshot.requires_consent(true).unwrap());
        snapshot.streams.push(zone);
        assert!(snapshot.requires_consent(true).unwrap());
        assert!(!snapshot.requires_consent(false).unwrap());
        snapshot.streams.push(other);
        assert!(snapshot.requires_consent(true).is_err());
        snapshot.streams.remove(0);
        assert!(snapshot.requires_consent(true).is_err());
    }

    fn record(name: &str, size: i64, next: usize) -> Vec<u8> {
        let name: Vec<_> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let mut data = vec![0; next.max(24 + name.len())];
        data[..4].copy_from_slice(&(next as u32).to_le_bytes());
        data[4..8].copy_from_slice(&(name.len() as u32).to_le_bytes());
        data[8..16].copy_from_slice(&size.to_le_bytes());
        data[24..24 + name.len()].copy_from_slice(&name);
        data
    }

    #[test]
    fn inventory_preserves_unicode_names_and_leaves_out_the_default_stream() {
        let mut data = record("::$DATA", 12, 48);
        data.extend(record(":Żółć:$DATA", 17, 56));
        data.extend(record(":A:$DATA", 0, 0));
        let named = parse_inventory(&data).unwrap();
        assert_eq!(
            named,
            [
                NamedStream {
                    suffix: ":A:$DATA".into(),
                    bytes: 0
                },
                NamedStream {
                    suffix: ":Żółć:$DATA".into(),
                    bytes: 17
                },
            ]
        );
        let mut truncated = data.clone();
        truncated.truncate(truncated.len() - 3);
        assert!(parse_inventory(&truncated).is_err());
        assert!(parse_inventory(&record(r":..\inny:$DATA", 0, 0)).is_err());
    }
}

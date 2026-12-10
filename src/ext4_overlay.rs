use crate::partition_reader::PartitionImage;
use fs_ext4::{
    block_io::BlockDevice,
    error::{Error, Result},
};
use inodex::image::DiskImage;
use std::{
    collections::HashMap,
    fs::File,
    io::{self, Read, Seek, SeekFrom, Write},
    sync::{Arc, Mutex},
};

const PAGE: usize = 4096;
const MAX_EVENTS: usize = 1_048_576;

pub struct LockedDisk(pub Mutex<PartitionImage>);

impl BlockDevice for LockedDisk {
    fn size_bytes(&self) -> u64 {
        self.0.lock().unwrap().len()
    }
    fn read_at(&self, pos: u64, buf: &mut [u8]) -> Result<()> {
        self.0
            .lock()
            .unwrap()
            .read_exact_at(pos, buf)
            .map_err(|e| Error::Io(io::Error::other(e)))
    }
    fn write_at(&self, pos: u64, buf: &[u8]) -> Result<()> {
        Ok(self.0.lock().unwrap().write_page(pos, buf)?)
    }
    fn flush(&self) -> Result<()> {
        Ok(self.0.lock().unwrap().flush()?)
    }
    fn is_writable(&self) -> bool {
        true
    }
}

struct Changes {
    log: File,
    last: HashMap<u64, u64>,
    events: Vec<Option<u64>>,
    end: u64,
}

// Keep the journal writer's original order and flush barriers, not just the final dirty pages.
// Validation, conflicts, preparation errors and cancellation never reach the backing device.
pub struct Overlay {
    device: Arc<dyn BlockDevice>,
    fs_len: u64,
    changes: Mutex<Changes>,
}

impl Overlay {
    pub fn new(device: Arc<dyn BlockDevice>, fs_len: u64) -> io::Result<Self> {
        if fs_len == 0 || !fs_len.is_multiple_of(PAGE as u64) || device.size_bytes() < fs_len {
            return Err(io::Error::other(
                "Rozmiar ext4 nie odpowiada granicom partycji.",
            ));
        }
        Ok(Self {
            device,
            fs_len,
            changes: Mutex::new(Changes {
                log: tempfile::tempfile()?,
                last: HashMap::new(),
                events: Vec::new(),
                end: 0,
            }),
        })
    }

    fn page(&self, c: &mut Changes, pos: u64, buf: &mut [u8; PAGE]) -> Result<()> {
        if let Some(&logged) = c.last.get(&pos) {
            c.log.seek(SeekFrom::Start(logged))?;
            c.log.read_exact(buf)?;
            Ok(())
        } else {
            self.device.read_at(pos, buf)
        }
    }

    fn bounds(&self, pos: u64, len: usize) -> Result<()> {
        if pos
            .checked_add(len as u64)
            .is_none_or(|end| end > self.size_bytes())
        {
            return Err(Error::InvalidArgument("outside selected partition"));
        }
        Ok(())
    }

    pub fn commit(self) -> io::Result<()> {
        let mut c = self.changes.into_inner().unwrap();
        c.log.flush()?;
        c.log.sync_data()?;
        c.log.seek(SeekFrom::Start(0))?;
        let mut page = [0; PAGE];
        for event in c.events {
            if let Some(pos) = event {
                c.log.read_exact(&mut page)?;
                self.device.write_at(pos, &page).map_err(io::Error::other)?;
            } else {
                self.device.flush().map_err(io::Error::other)?;
            }
        }
        self.device.flush().map_err(io::Error::other)
    }
}

impl BlockDevice for Overlay {
    // GPT partitions may have spare sectors after the last complete filesystem block.
    fn size_bytes(&self) -> u64 {
        self.fs_len
    }
    fn is_writable(&self) -> bool {
        true
    }
    fn read_at(&self, mut pos: u64, mut buf: &mut [u8]) -> Result<()> {
        self.bounds(pos, buf.len())?;
        let mut c = self.changes.lock().unwrap();
        let mut page = [0; PAGE];
        while !buf.is_empty() {
            let i = (pos % PAGE as u64) as usize;
            let n = (PAGE - i).min(buf.len());
            self.page(&mut c, pos - i as u64, &mut page)?;
            buf[..n].copy_from_slice(&page[i..i + n]);
            buf = &mut buf[n..];
            pos += n as u64;
        }
        Ok(())
    }
    fn write_at(&self, mut pos: u64, mut buf: &[u8]) -> Result<()> {
        self.bounds(pos, buf.len())?;
        let mut c = self.changes.lock().unwrap();
        let mut page = [0; PAGE];
        while !buf.is_empty() {
            if c.events.len() >= MAX_EVENTS {
                return Err(Error::Unsupported(
                    "temporary transaction exceeds 4 GiB; copy fewer files at once",
                ));
            }
            let i = (pos % PAGE as u64) as usize;
            let start = pos - i as u64;
            let n = (PAGE - i).min(buf.len());
            if n != PAGE {
                self.page(&mut c, start, &mut page)?;
            }
            page[i..i + n].copy_from_slice(&buf[..n]);
            let end = c.end;
            c.log.seek(SeekFrom::Start(end))?;
            c.log.write_all(&page)?;
            c.last.insert(start, end);
            c.end += PAGE as u64;
            c.events.push(Some(start));
            buf = &buf[n..];
            pos += n as u64;
        }
        Ok(())
    }
    fn flush(&self) -> Result<()> {
        let mut c = self.changes.lock().unwrap();
        if matches!(c.events.last(), Some(Some(_))) {
            c.events.push(None);
        }
        Ok(())
    }
}

pub struct ReadView(pub Arc<dyn BlockDevice>);
impl ext4_view::Ext4Read for ReadView {
    fn read(
        &mut self,
        pos: u64,
        buf: &mut [u8],
    ) -> std::result::Result<(), Box<dyn std::error::Error + Send + Sync>> {
        self.0.read_at(pos, buf).map_err(Into::into)
    }
}

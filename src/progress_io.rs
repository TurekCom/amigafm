use super::{ItemCounts, ProgressEvent, ProgressReporter, WM_PROGRESS_EVENT, build_progress_lines};
use std::io::{self, Read, Write};
use std::path::PathBuf;
use std::sync::{
    Arc,
    atomic::{AtomicBool, Ordering},
    mpsc::Sender,
};
use std::time::{Duration, Instant};
use windows_sys::Win32::{Foundation::HWND, UI::WindowsAndMessaging::PostMessageW};

pub(super) fn copy_sized(
    reader: impl Read,
    mut writer: impl Write,
    expected: u64,
) -> io::Result<u64> {
    let mut input = io::BufReader::with_capacity(64 * 1024, reader);
    let bytes = io::copy(&mut input, &mut writer)?;
    writer.flush()?;
    if bytes != expected {
        return Err(io::Error::other(format!(
            "Rozmiar pliku zmienił się podczas transferu: przesłano {bytes} z {expected} bajtów."
        )));
    }
    Ok(bytes)
}

#[derive(Clone, Copy, Default)]
pub(super) enum Phase {
    #[default]
    Direct,
    Download(ItemCounts),
    Upload(ItemCounts),
}

impl Phase {
    pub(super) fn visible(self, raw: ItemCounts) -> ItemCounts {
        match self {
            Self::Direct => raw,
            Self::Download(base) => ItemCounts {
                bytes: base.bytes + raw.bytes.saturating_sub(base.bytes) / 2,
                ..base
            },
            Self::Upload(base) => ItemCounts {
                bytes: base.bytes + raw.bytes.saturating_sub(base.bytes).div_ceil(2),
                ..raw
            },
        }
    }
}

pub(super) fn percent(done: ItemCounts, total: ItemCounts) -> Option<u8> {
    let (n, d) = if total.bytes > 0 {
        (u128::from(done.bytes), u128::from(total.bytes))
    } else {
        (
            (done.files + done.directories) as u128,
            (total.files + total.directories) as u128,
        )
    };
    (d > 0).then(|| (n.saturating_mul(100) / d).min(100) as u8)
}

pub(super) struct Meter<T> {
    inner: T,
    raw: ItemCounts,
    total: ItemCounts,
    phase: Phase,
    sender: Sender<ProgressEvent>,
    window: usize,
    cancel: Arc<AtomicBool>,
    started: Instant,
    last: Instant,
    previous: Option<u8>,
    action: &'static str,
    status: String,
    current: Option<PathBuf>,
    destination: Option<PathBuf>,
}

impl<T> Meter<T> {
    pub(super) fn new(inner: T, p: &ProgressReporter) -> Self {
        Self {
            inner,
            raw: p.processed,
            total: p.total,
            phase: p.phase,
            sender: p.sender.clone(),
            window: p.notify_hwnd as usize,
            cancel: p.cancel_flag.clone(),
            started: p.started_at,
            last: Instant::now(),
            previous: percent(p.phase.visible(p.processed), p.total),
            action: p.action,
            status: p.status.clone(),
            current: p.current.clone(),
            destination: p.destination.clone(),
        }
    }
    fn check(&self) -> io::Result<()> {
        if self.cancel.load(Ordering::Relaxed) {
            Err(io::Error::other("anulowano transfer"))
        } else {
            Ok(())
        }
    }
    fn advance(&mut self, n: usize) {
        if n == 0 {
            return;
        }
        self.raw.bytes = self.raw.bytes.saturating_add(n as u64);
        let visible = self.phase.visible(self.raw);
        let value = percent(visible, self.total);
        if value == self.previous && self.last.elapsed() < Duration::from_millis(250) {
            return;
        }
        self.last = Instant::now();
        self.previous = value;
        let lines = build_progress_lines(
            self.action,
            &self.status,
            self.current.as_deref(),
            self.destination.as_deref(),
            visible,
            self.total,
            self.started.elapsed(),
        );
        if self
            .sender
            .send(ProgressEvent::Measured(lines, value))
            .is_ok()
        {
            unsafe {
                PostMessageW(self.window as HWND, WM_PROGRESS_EVENT, 0, 0);
            }
        }
    }
}

impl<T: Read> Read for Meter<T> {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        self.check()?;
        let n = self.inner.read(buf)?;
        self.advance(n);
        Ok(n)
    }
}
impl<T: Write> Write for Meter<T> {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        self.check()?;
        let n = self.inner.write(buf)?;
        self.advance(n);
        Ok(n)
    }
    fn flush(&mut self) -> io::Result<()> {
        self.inner.flush()
    }
}

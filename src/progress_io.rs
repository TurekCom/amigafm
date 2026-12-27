use super::{ItemCounts, ProgressEvent, ProgressReporter, WM_PROGRESS_EVENT, build_measured_progress_lines};
use std::io::{self, Read, Write};
use std::path::PathBuf;
use std::sync::{
    Arc,
    atomic::{AtomicBool, Ordering},
    mpsc::Sender,
};
use std::time::{Duration, Instant};
use windows_sys::Win32::{Foundation::HWND, UI::WindowsAndMessaging::PostMessageW};

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
#[serde(from = "u8", into = "u8")]
#[repr(u8)]
pub(super) enum ProgressSpeech {
    #[default]
    ResultOnly = 0,
    One = 1,
    Five = 5,
    Ten = 10,
    TwentyFive = 25,
}

impl From<u8> for ProgressSpeech {
    fn from(value: u8) -> Self {
        match value {
            0 => Self::ResultOnly,
            1 => Self::One,
            5 => Self::Five,
            10 => Self::Ten,
            25 => Self::TwentyFive,
            _ => Self::default(),
        }
    }
}

impl From<ProgressSpeech> for u8 {
    fn from(mode: ProgressSpeech) -> Self {
        mode as u8
    }
}

pub(super) struct SpokenProgress {
    mode: ProgressSpeech,
    last_percent: u8,
    last_spoken_at: Instant,
}

impl SpokenProgress {
    pub(super) fn new(mode: ProgressSpeech, started_at: Instant) -> Self {
        Self {
            mode,
            last_percent: 0,
            last_spoken_at: started_at,
        }
    }

    pub(super) fn observe(&mut self, percent: u8, now: Instant) -> Option<u8> {
        if self.mode == ProgressSpeech::ResultOnly
            || percent >= 100
            || percent.saturating_sub(self.last_percent) < u8::from(self.mode)
            || now.duration_since(self.last_spoken_at) < Duration::from_secs(1)
        {
            return None;
        }
        self.last_percent = percent;
        self.last_spoken_at = now;
        Some(percent)
    }
}

pub(super) fn copy_sized(
    reader: impl Read,
    mut writer: impl Write,
    expected: u64,
) -> io::Result<u64> {
    let mut input = io::BufReader::with_capacity(64 * 1024, reader);
    let bytes = io::copy(&mut input, &mut writer)?;
    writer.flush()?;
    confirm_size(bytes, expected)
}

/// Each SFTP write waits for a reply, so larger packets need fewer round trips.
/// The library gives up on a reply after 10 seconds, so a slow link keeps small ones.
pub(super) fn copy_to_sftp(
    mut reader: impl Read,
    mut writer: impl Write,
    expected: u64,
) -> io::Result<u64> {
    const SMALL: usize = 64 * 1024;
    // The most that OpenSSH accepts in one packet.
    const LARGE: usize = 255 * 1024;
    let mut buffer = vec![0; LARGE];
    let mut packet = SMALL;
    let mut bytes = 0;
    loop {
        let count = match reader.read(&mut buffer[..packet]) {
            Ok(0) => break,
            Ok(count) => count,
            Err(error) if error.kind() == io::ErrorKind::Interrupted => continue,
            Err(error) => return Err(error),
        };
        let start = Instant::now();
        writer.write_all(&buffer[..count])?;
        bytes += count as u64;
        packet = if start.elapsed() < Duration::from_millis(250) { LARGE } else { SMALL };
    }
    writer.flush()?;
    confirm_size(bytes, expected)
}

fn confirm_size(bytes: u64, expected: u64) -> io::Result<u64> {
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

#[derive(Clone, Copy, Default)]
pub(super) struct PublicationProgress {
    pub(super) pending: Option<ItemCounts>,
    pub(super) skipped: ItemCounts,
}

pub(super) struct Measurements {
    pub(super) transferred: ItemCounts,
    pub(super) saved: ItemCounts,
    pub(super) total: ItemCounts,
    pub(super) percent: Option<u8>,
}

impl PublicationProgress {
    pub(super) fn measure(self, transferred: ItemCounts, total: ItemCounts) -> Measurements {
        let settled = self.pending.unwrap_or(transferred);
        let saved = ItemCounts {
            files: settled.files.saturating_sub(self.skipped.files),
            directories: settled.directories.saturating_sub(self.skipped.directories),
            bytes: settled.bytes.saturating_sub(self.skipped.bytes),
        };
        let percent = if self.pending.is_some() {
            percent(transferred, total).map(|value| value.min(99))
        } else {
            percent(transferred, total)
        };
        Measurements { transferred, saved, total, percent }
    }
}

pub(super) struct Meter<T> {
    inner: T,
    raw: ItemCounts,
    total: ItemCounts,
    phase: Phase,
    publication: PublicationProgress,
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
            publication: p.publication,
            sender: p.sender.clone(),
            window: p.notify_hwnd as usize,
            cancel: p.cancel_flag.clone(),
            started: p.started_at,
            last: Instant::now(),
            previous: p.measurements().percent,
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
        let measured = self.publication.measure(self.phase.visible(self.raw), self.total);
        let value = measured.percent;
        if value == self.previous && self.last.elapsed() < Duration::from_millis(250) {
            return;
        }
        self.last = Instant::now();
        self.previous = value;
        let lines = build_measured_progress_lines(
            self.action,
            &self.status,
            self.current.as_deref(),
            self.destination.as_deref(),
            measured,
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::PersistedAppSettings;

    #[test]
    fn sftp_upload_uses_large_packets_until_the_link_is_slow() {
        struct Server(Vec<usize>);
        impl Write for &mut Server {
            fn write(&mut self, data: &[u8]) -> io::Result<usize> {
                self.0.push(data.len());
                if self.0.len() == 2 {
                    std::thread::sleep(Duration::from_millis(1100));
                }
                Ok(data.len())
            }
            fn flush(&mut self) -> io::Result<()> {
                Ok(())
            }
        }
        let (small, large) = (64 * 1024, 255 * 1024);
        let data = vec![7; 2 * small + 2 * large + 1];
        let mut server = Server(Vec::new());
        let size = data.len() as u64;
        assert_eq!(copy_to_sftp(&data[..], &mut server, size).unwrap(), size);
        assert_eq!(server.0, [small, large, small, large, 1]);
        assert!(copy_to_sftp(&data[..], &mut Server(Vec::new()), size + 1).is_err());
    }

    #[test]
    fn announces_current_progress_at_most_once_a_second_without_catching_up() {
        let start = Instant::now();
        let after = |ms| start + Duration::from_millis(ms);
        let mut spoken = SpokenProgress::new(ProgressSpeech::Ten, start);
        assert_eq!(spoken.observe(25, after(250)), None);
        assert_eq!(spoken.observe(35, after(1000)), Some(35));
        assert_eq!(spoken.observe(55, after(1250)), None);
        assert_eq!(spoken.observe(42, after(2000)), None);
        assert_eq!(spoken.observe(57, after(2010)), Some(57));
        assert_eq!(spoken.observe(52, after(3010)), None);
        assert_eq!(spoken.observe(100, after(3010)), None);
        assert_eq!(spoken.observe(99, after(3100)), Some(99));
    }

    #[test]
    fn each_setting_controls_intermediate_announcements() {
        let start = Instant::now();
        let now = start + Duration::from_secs(2);
        for mode in [
            ProgressSpeech::One,
            ProgressSpeech::Five,
            ProgressSpeech::Ten,
            ProgressSpeech::TwentyFive,
        ] {
            let step = u8::from(mode);
            let mut spoken = SpokenProgress::new(mode, start);
            assert_eq!(spoken.observe(step - 1, now), None);
            assert_eq!(spoken.observe(step, now), Some(step));
        }
        let mut result_only = SpokenProgress::new(ProgressSpeech::ResultOnly, start);
        assert_eq!(result_only.observe(50, now), None);
        assert_eq!(result_only.observe(99, now), None);
    }

    #[test]
    fn progress_is_quiet_by_default_and_preserves_explicit_choices() {
        let read = |json| serde_json::from_str::<PersistedAppSettings>(json).unwrap();
        assert_eq!(read("{}").progress_speech, ProgressSpeech::ResultOnly);
        let unknown = read(r#"{"progress_speech":7,"check_updates_on_start":true}"#);
        assert_eq!(unknown.progress_speech, ProgressSpeech::ResultOnly);
        assert!(unknown.check_updates_on_start);
        assert_eq!(read(r#"{"progress_speech":10}"#).progress_speech, ProgressSpeech::Ten);

        let selected = read(r#"{"progress_speech":0}"#);
        assert_eq!(selected.progress_speech, ProgressSpeech::ResultOnly);
        assert_eq!(
            serde_json::to_value(selected).unwrap()["progress_speech"],
            0
        );
    }
}

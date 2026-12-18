//! Metadata only. File inspection and the recursive walk run on existing workers.
use super::{
    BASS_DEVICE_NO_SOUND, BASS_POS_BYTE, BassBool, BassHandle, BassRuntime, file_details,
    is_media_extension, load_bass_symbol, media_window, transfer_io::LocalPathState,
};
use std::collections::{HashMap, HashSet, VecDeque};
use std::fs;
use std::os::windows::{
    fs::{MetadataExt, OpenOptionsExt},
    io::AsRawHandle,
};
use std::path::{Component, Path, Prefix};
use std::sync::{
    LazyLock, Mutex,
    atomic::{AtomicBool, Ordering},
};
use windows_sys::Win32::Storage::FileSystem::{
    FILE_ATTRIBUTE_OFFLINE, FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS, FILE_ATTRIBUTE_RECALL_ON_OPEN,
    FILE_ATTRIBUTE_REPARSE_POINT, FILE_FLAG_OPEN_NO_RECALL, FILE_FLAG_OPEN_REPARSE_POINT,
};

const EXCLUDED: u32 = FILE_ATTRIBUTE_OFFLINE
    | FILE_ATTRIBUTE_RECALL_ON_OPEN
    | FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS
    | FILE_ATTRIBUTE_REPARSE_POINT;
const MAX_FILES: usize = 4096;
const BASS_FILE_HANDLE: i32 = 4;
const BASS_STREAM_DECODE: u32 = 0x200000;
const BASS_ATTRIB_BITRATE: u32 = 12;

#[derive(Default, Debug, PartialEq, Eq)]
pub(super) struct Audio {
    pub duration: Option<String>,
    pub bitrate: Option<String>,
    pub frequency: Option<String>,
    pub channels: Option<String>,
}
#[derive(Clone, Copy, Default)]
struct Metadata {
    seconds: Option<f64>,
    kbps: Option<u32>,
    hz: u32,
    channels: u32,
}

fn duration(seconds: f64) -> String {
    let seconds = seconds.round() as u64;
    match seconds {
        0 => "poniżej sekundy".to_owned(),
        1 => "1 sekunda".to_owned(),
        2..=59 if matches!(seconds % 10, 2..=4) && !matches!(seconds, 12..=14) => {
            format!("{seconds} sekundy")
        }
        2..=59 => format!("{seconds} sekund"),
        _ => media_window::time(seconds),
    }
}
impl Metadata {
    fn labels(self) -> Audio {
        Audio {
            duration: self.seconds.map(duration),
            bitrate: self.kbps.map(|n| format!("{n} kbps")),
            frequency: (self.hz != 0).then(|| {
                let khz = format!("{},{:03}", self.hz / 1000, self.hz % 1000);
                format!("{} kHz", khz.trim_end_matches('0').trim_end_matches(','))
            }),
            channels: match self.channels {
                0 => None,
                1 => Some("Mono".into()),
                2 => Some("Stereo".into()),
                n if matches!(n % 10, 2..=4) && !matches!(n % 100, 12..=14) => {
                    Some(format!("{n} kanały"))
                }
                n => Some(format!("{n} kanałów")),
            },
        }
    }
}

#[repr(C)]
struct ChannelInfo {
    frequency: u32,
    channels: u32,
    flags: u32,
    channel_type: u32,
    original_resolution: u32,
    plugin: u32,
    sample: u32,
    filename: *const u8,
}

type Version = unsafe extern "system" fn() -> u32;
type Device = unsafe extern "system" fn(u32) -> BassBool;
type GetAttribute = unsafe extern "system" fn(BassHandle, u32, *mut f32) -> BassBool;
type GetChannelInfo = unsafe extern "system" fn(BassHandle, *mut ChannelInfo) -> BassBool;

fn inspect(bass: &BassRuntime, file: &fs::File) -> Option<Metadata> {
    // BASS 2.4.18 introduced BASS_FILE_HANDLE. On older versions that
    // argument could be interpreted as a memory pointer. Never retry by name.
    unsafe {
        let version = load_bass_symbol::<Version>(&bass._library, b"BASS_GetVersion\0").ok()?();
        if !(0x0204_1200..0x0205_0000).contains(&version) {
            return None;
        }
        let stream = (bass.stream_create_file)(
            BASS_FILE_HANDLE,
            file.as_raw_handle().cast_const(),
            0,
            0,
            BASS_STREAM_DECODE,
        );
        if stream == 0 {
            return None;
        }
        let mut m = Metadata::default();
        if let Some(api) = &bass.transport {
            m.seconds = api
                .seconds(stream, (api.length)(stream, BASS_POS_BYTE))
                .filter(|n| *n > 0.0);
        }
        if let Ok(read) =
            load_bass_symbol::<GetAttribute>(&bass._library, b"BASS_ChannelGetAttribute\0")
        {
            let mut bitrate = 0.0;
            if read(stream, BASS_ATTRIB_BITRATE, &mut bitrate) != 0
                && bitrate.is_finite()
                && bitrate >= 0.5
            {
                m.kbps = Some(bitrate.round() as u32);
            }
        }
        if let Ok(read) =
            load_bass_symbol::<GetChannelInfo>(&bass._library, b"BASS_ChannelGetInfo\0")
        {
            let mut info = std::mem::MaybeUninit::zeroed();
            if read(stream, info.as_mut_ptr()) != 0 {
                let info = info.assume_init();
                m.hz = info.frequency;
                m.channels = info.channels;
            }
        }
        (bass.stream_free)(stream);
        Some(m)
    }
}

// One no-sound decoder per application, never a new sound output per folder
// or file. Device selection is thread-local in BASS. The preview worker uses
// its own runtime if it already has one, without changing its device or state.
static SILENT: Mutex<Option<BassRuntime>> = Mutex::new(None);
fn select_silent(bass: &BassRuntime) -> bool {
    unsafe {
        load_bass_symbol::<Device>(&bass._library, b"BASS_SetDevice\0")
            .is_ok_and(|set| set(BASS_DEVICE_NO_SOUND as u32) != 0)
    }
}
fn decode(
    playback: Option<&BassRuntime>,
    file: &fs::File,
    cancel: &AtomicBool,
) -> Option<Metadata> {
    if let Some(bass) = playback {
        return inspect(bass, file);
    }
    let mut slot = SILENT
        .lock()
        .unwrap_or_else(std::sync::PoisonError::into_inner);
    if cancel.load(Ordering::Acquire) {
        return None;
    }
    if slot.is_none() {
        *slot = unsafe { BassRuntime::load(BASS_DEVICE_NO_SOUND) }.ok();
    }
    let bass = slot.as_ref()?;
    if !select_silent(bass) || cancel.load(Ordering::Acquire) {
        return None;
    }
    inspect(bass, file)
}

pub(super) fn shutdown() {
    let mut slot = SILENT
        .lock()
        .unwrap_or_else(std::sync::PoisonError::into_inner);
    if slot.as_ref().is_some_and(select_silent)
        && let Some(runtime) = slot.take()
    {
        unsafe { runtime.shutdown() }
    }
}

type Identity = (u32, [u32; 2]);
#[derive(Default)]
struct Cache {
    items: HashMap<Identity, (LocalPathState, Metadata)>,
    order: VecDeque<Identity>,
}
impl Cache {
    fn remember(&mut self, id: Identity, state: LocalPathState, m: Metadata) {
        if self.items.insert(id, (state, m)).is_none() {
            self.order.push_back(id);
            if self.order.len() > MAX_FILES
                && let Some(first) = self.order.pop_front()
            {
                self.items.remove(&first);
            }
        }
    }
}
static CACHE: LazyLock<Mutex<Cache>> = LazyLock::new(Default::default);
fn drive(path: &Path) -> bool {
    path.is_absolute()
        && matches!(path.components().next(),Some(Component::Prefix(p))
        if matches!(p.kind(),Prefix::Disk(_)|Prefix::VerbatimDisk(_)))
}
fn safe(attributes: u32) -> bool {
    attributes & EXCLUDED == 0
}
// A CBR MP3 with a seek table can have a slightly larger estimated bitrate
// than the actual audio, especially in short clips. Only use the declared
// rate for an Info frame followed by a matching first audio frame. An Xing
// or VBRI header must retain the decoder's average, even near a CBR value.
fn fixed_mp3_rate(mut source: impl std::io::Read + std::io::Seek) -> Option<u32> {
    use std::io::SeekFrom;
    let mut tag = [0u8; 10];
    source.seek(SeekFrom::Start(0)).ok()?;
    source.read_exact(&mut tag).ok()?;
    let start = if &tag[..3] == b"ID3" {
        if !(2..=4).contains(&tag[3]) || tag[6..].iter().any(|b| b & 0x80 != 0) {
            return None;
        }
        let size = tag[6..].iter().fold(0u64, |n, &b| (n << 7) + u64::from(b));
        let footer = tag[3] == 4 && tag[5] & 0x10 != 0;
        10 + size + if footer { 10 } else { 0 }
    } else {
        0
    };
    source.seek(SeekFrom::Start(start)).ok()?;
    let mut frame = [0u8; 42];
    source.read_exact(&mut frame).ok()?;
    if frame[0] != 0xff || frame[1] & 0xe6 != 0xe2 {
        return None;
    }
    let version = (frame[1] >> 3) & 3;
    let (shift, factor) = match version {
        3 => (0, 144_000u64),
        2 => (1, 72_000),
        0 => (2, 72_000),
        _ => return None,
    };
    let side = match (version == 3, frame[3] >> 6 == 3) {
        (true, false) => 32,
        (false, true) => 9,
        _ => 17,
    };
    let marker = 4 + side + if frame[1] & 1 == 0 { 2 } else { 0 };
    if &frame[marker..marker + 4] != b"Info" {
        return None;
    }
    let table = if version == 3 {
        [
            32u32, 40, 48, 56, 64, 80, 96, 112, 128, 160, 192, 224, 256, 320,
        ]
    } else {
        [8, 16, 24, 32, 40, 48, 56, 64, 80, 96, 112, 128, 144, 160]
    };
    let rate = *table.get(usize::from(frame[2] >> 4).checked_sub(1)?)?;
    let hz = *[44_100u64, 48_000, 32_000].get(usize::from((frame[2] >> 2) & 3))? >> shift;
    let length = factor * u64::from(rate) / hz + u64::from((frame[2] >> 1) & 1);
    source.seek(SeekFrom::Start(start + length)).ok()?;
    let mut next = [0u8; 4];
    source.read_exact(&mut next).ok()?;
    (next[0] == 0xff && next[1] & 0xfe == frame[1] & 0xfe && next[2] & 0xfc == frame[2] & 0xfc)
        .then_some(rate)
}

fn reported_rate(path: &Path, file: &fs::File, estimate: Option<u32>) -> Option<u32> {
    if path
        .extension()
        .is_some_and(|s| s.eq_ignore_ascii_case("mp3"))
    {
        fixed_mp3_rate(file).or(estimate)
    } else {
        estimate
    }
}

fn probe(
    bass: Option<&BassRuntime>,
    path: &Path,
    entry: &fs::Metadata,
    cancel: &AtomicBool,
) -> Option<(Option<Identity>, Metadata)> {
    if cancel.load(Ordering::Acquire)
        || !drive(path)
        || !entry.is_file()
        || !safe(entry.file_attributes())
        || entry.len() == 0
    {
        return None;
    }
    let handle = fs::OpenOptions::new()
        .read(true)
        .custom_flags(FILE_FLAG_OPEN_NO_RECALL | FILE_FLAG_OPEN_REPARSE_POINT)
        .open(path)
        .ok()?;
    let actual = handle.metadata().ok()?;
    if !actual.is_file()
        || !safe(actual.file_attributes())
        || actual.len() != entry.len()
        || actual.last_write_time() != entry.last_write_time()
        || cancel.load(Ordering::Acquire)
    {
        return None;
    }
    let state = LocalPathState::read_handle(&handle).ok()?;
    let id = state.file_identity();
    if let Some(id) = id
        && let Some((before, m)) = CACHE
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner)
            .items
            .get(&id)
        && before == &state
    {
        return Some((Some(id), *m));
    }
    let mut m = decode(bass, &handle, cancel)?;
    m.kbps = reported_rate(path, &handle, m.kbps);
    if cancel.load(Ordering::Acquire) || LocalPathState::read_handle(&handle).ok()? != state {
        return None;
    }
    if let Some(id) = id {
        CACHE
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner)
            .remember(id, state, m);
    }
    Some((id, m))
}

pub(super) fn file(bass: Option<&BassRuntime>, path: &Path, cancel: &AtomicBool) -> Audio {
    if cancel.load(Ordering::Acquire)
        || !drive(path)
        || !is_media_extension(path)
        || !file_details::is_local_volume(path)
    {
        return Audio::default();
    }
    fs::symlink_metadata(path)
        .ok()
        .and_then(|entry| probe(bass, path, &entry, cancel))
        .filter(|_| !cancel.load(Ordering::Acquire))
        .map_or_else(Audio::default, |(_, m)| m.labels())
}

// Count audio, not the soundtracks of movies that happen to be nearby.
fn audio_file(path: &Path) -> bool {
    path.extension().and_then(|s| s.to_str()).is_some_and(|s| {
        matches!(
            s.to_ascii_lowercase().as_str(),
            "aac"
                | "ac3"
                | "aif"
                | "aifc"
                | "aiff"
                | "alac"
                | "amr"
                | "ape"
                | "au"
                | "caf"
                | "dff"
                | "dsf"
                | "dts"
                | "flac"
                | "it"
                | "m4a"
                | "m4b"
                | "m4p"
                | "mid"
                | "midi"
                | "mka"
                | "mod"
                | "mp1"
                | "mp2"
                | "mp3"
                | "mpa"
                | "mpc"
                | "mpga"
                | "oga"
                | "ogg"
                | "opus"
                | "ra"
                | "s3m"
                | "spx"
                | "tak"
                | "tta"
                | "umx"
                | "wav"
                | "wma"
                | "wv"
                | "xm"
        )
    })
}

#[derive(Default)]
pub(super) struct Folder {
    attempted: usize,
    skipped: usize,
    seen: HashSet<Identity>,
    total: f64,
    limited: bool,
}
impl Folder {
    /// Called only from the local-volume walk, never from panel rendering.
    pub(super) fn include(&mut self, path: &Path, metadata: &fs::Metadata, cancel: &AtomicBool) {
        if cancel.load(Ordering::Acquire) || !audio_file(path) {
            return;
        }
        if !safe(metadata.file_attributes()) {
            self.skipped += 1;
            return;
        }
        if self.attempted >= MAX_FILES {
            self.limited = true;
            self.skipped += 1;
            return;
        }
        self.attempted += 1;
        if let Some((
            id,
            Metadata {
                seconds: Some(seconds),
                ..
            },
        )) = probe(None, path, metadata, cancel)
        {
            if id.is_none_or(|key| self.seen.insert(key)) {
                // Round once after summing, never round down every short clip.
                self.total += seconds;
            }
        } else {
            self.skipped += 1;
        }
    }
    pub(super) fn summary(&self, incomplete: bool) -> Option<String> {
        if self.total == 0.0 && self.skipped == 0 {
            return None;
        }
        let mut text = if self.total == 0.0 {
            "Nie udało się odczytać czasu nagrań".to_owned()
        } else if incomplete || self.skipped != 0 {
            format!("Czas odczytanych nagrań {}", duration(self.total))
        } else {
            format!("Łączny czas nagrań {}", duration(self.total))
        };
        if self.skipped != 0 {
            text.push_str(&format!(". Pominięto nagrań {}", self.skipped));
        }
        if self.limited {
            text.push_str(&format!(". Osiągnięto limit {MAX_FILES} plików audio"));
        }
        Some(text)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn short_and_long_labels() {
        assert_eq!(duration(0.13), "poniżej sekundy");
        assert_eq!(duration(1.0), "1 sekunda");
        assert_eq!(duration(4.0), "4 sekundy");
        assert_eq!(duration(13.0), "13 sekund");
        assert_eq!(duration(24.0), "24 sekundy");
        assert_eq!(duration(236.0), "3:56");
        assert_eq!(duration(3843.0), "1:04:03");
        let labels = Metadata {
            seconds: Some(23.),
            kbps: Some(128),
            hz: 44100,
            channels: 2,
        }
        .labels();
        assert_eq!(labels.duration.as_deref(), Some("23 sekundy"));
        assert_eq!(labels.bitrate.as_deref(), Some("128 kbps"));
        assert_eq!(labels.frequency.as_deref(), Some("44,1 kHz"));
        assert_eq!(labels.channels.as_deref(), Some("Stereo"));
        assert_eq!(Metadata::default().labels(), Audio::default());
    }
    #[test]
    fn offline_and_linked_items_are_skipped() {
        for flag in [
            FILE_ATTRIBUTE_REPARSE_POINT,
            FILE_ATTRIBUTE_OFFLINE,
            FILE_ATTRIBUTE_RECALL_ON_OPEN,
            FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS,
        ] {
            assert!(!safe(flag | 32));
        }
        let cancel = AtomicBool::new(false);
        assert!(safe(32));
        assert_eq!(
            file(None, Path::new(r"\\server\share\file.mp3"), &cancel),
            Audio::default()
        );
        let mut f = Folder::default();
        let dir = tempfile::tempdir().unwrap();
        let metadata = fs::metadata(dir.path()).unwrap();
        for path in ["film.MKV", "film.mp4", "artykuł.docx", "folder"] {
            f.include(Path::new(path), &metadata, &cancel);
        }
        assert!(f.summary(false).is_none());
        cancel.store(true, Ordering::Release);
        f.include(Path::new("anulowano.wav"), &metadata, &cancel);
        assert!(f.summary(false).is_none());
        cancel.store(false, Ordering::Release);
        f.attempted = MAX_FILES;
        f.include(Path::new("limit.FLAC"), &metadata, &cancel);
        assert!(f.summary(false).unwrap().contains("limit"));
    }
    #[test]
    fn folder_partial_and_rounding() {
        let mut f = Folder {
            total: 1.6 + 1.6,
            ..Default::default()
        };
        assert_eq!(
            f.summary(false).as_deref(),
            Some("Łączny czas nagrań 3 sekundy")
        );
        assert_eq!(
            f.summary(true).as_deref(),
            Some("Czas odczytanych nagrań 3 sekundy")
        );
        f.skipped = 2;
        assert_eq!(
            f.summary(false).as_deref(),
            Some("Czas odczytanych nagrań 3 sekundy. Pominięto nagrań 2")
        );
        f.total = 0.0;
        assert!(f.summary(false).unwrap().starts_with("Nie udało"));
    }
    #[test]
    fn cbr_requires_info_and_matching_layer_three_audio() {
        use std::io::Cursor;
        let mut bytes = vec![0u8; 500];
        bytes[..4].copy_from_slice(&[0xff, 0xfb, 0x90, 0x64]);
        bytes[417..421].copy_from_slice(&[0xff, 0xfb, 0x92, 0x64]);
        bytes[36..40].copy_from_slice(b"Info");
        assert_eq!(fixed_mp3_rate(Cursor::new(&bytes)), Some(128));
        for marker in [b"Xing", b"VBRI", b"    "] {
            bytes[36..40].copy_from_slice(marker);
            let exact = fixed_mp3_rate(Cursor::new(&bytes));
            assert_eq!(exact, None);
            assert_eq!(exact.or(Some(129)), Some(129));
        }
        bytes[36..40].copy_from_slice(b"Info");
        bytes[419] = 0xa2;
        assert_eq!(fixed_mp3_rate(Cursor::new(&bytes)), None);
        bytes[419] = 0x92;
        assert_eq!(fixed_mp3_rate(Cursor::new(&bytes[..421])), Some(128));
        assert_eq!(fixed_mp3_rate(Cursor::new(&bytes[..420])), None);
        assert!(fixed_mp3_rate(Cursor::new(b"ID3\x04\x00\x00\xff\xff\xff\xff")).is_none());
    }

    #[test]
    #[ignore = "Wymaga BASS i AMIGAFM_FFMPEG_EXE. Próbka wykonywana bez odtwarzania."]
    fn variable_mp3_keeps_decoder_estimate() {
        let folder = tempfile::tempdir().unwrap();
        let path = folder.path().join("Zmienny bitrate.mp3");
        let ffmpeg = std::env::var_os("AMIGAFM_FFMPEG_EXE").unwrap();
        let result = std::process::Command::new(ffmpeg)
            .args([
                "-nostdin",
                "-v",
                "error",
                "-f",
                "lavfi",
                "-i",
                "anoisesrc=duration=4:amplitude=0.0002:seed=9:sample_rate=44100",
                "-c:a",
                "libmp3lame",
                "-q:a",
                "4",
                "-threads",
                "1",
            ])
            .arg(&path)
            .output()
            .unwrap();
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        let cancel = AtomicBool::new(false);
        let sample = fs::File::open(&path).unwrap();
        let rate = decode(None, &sample, &cancel).unwrap().kbps.unwrap();
        assert_eq!(fixed_mp3_rate(&sample), None);
        let spoken = file(None, &path, &cancel).bitrate.unwrap();
        eprintln!("VBR {spoken}, dekoder {rate} kbps");
        assert_eq!(spoken, format!("{rate} kbps"));
        shutdown();
    }

    #[test]
    #[ignore = "Uses installed BASS 2.4.18 or newer in decode-only mode, no playback"]
    fn local_silent_files_duration_and_bitrate() {
        fn wave(n: u32) -> Vec<u8> {
            let mut wav = b"RIFF".to_vec();
            wav.extend((36 + n).to_le_bytes());
            wav.extend(b"WAVEfmt ");
            wav.extend(16u32.to_le_bytes());
            wav.extend([1, 0, 1, 0]);
            wav.extend(8000u32.to_le_bytes());
            wav.extend(16000u32.to_le_bytes());
            wav.extend([2, 0, 16, 0]);
            wav.extend(b"data");
            wav.extend(n.to_le_bytes());
            wav.resize(44 + n as usize, 0);
            wav
        }
        let folder = tempfile::tempdir().unwrap();
        let a = folder.path().join("Łódź.wav");
        let b = folder.path().join("Próba.WAV");
        let link = folder.path().join("druga nazwa.wav");
        fs::write(&a, wave(25600)).unwrap();
        fs::write(&b, wave(25600)).unwrap();
        fs::hard_link(&a, &link).unwrap();
        let cancel = AtomicBool::new(false);
        let info = file(None, &a, &cancel);
        assert_eq!(info.duration.as_deref(), Some("2 sekundy"), "{info:?}");
        assert_eq!(info.frequency.as_deref(), Some("8 kHz"));
        assert_eq!(info.channels.as_deref(), Some("Mono"));
        assert_eq!(info.bitrate.as_deref(), Some("128 kbps"));
        let mut f = Folder::default();
        for p in [&a, &link, &b] {
            f.include(p, &fs::metadata(p).unwrap(), &cancel);
        }
        assert_eq!(
            f.summary(false).as_deref(),
            Some("Łączny czas nagrań 3 sekundy")
        );
        fs::write(&a, wave(64000)).unwrap();
        assert_eq!(
            file(None, &a, &cancel).duration.as_deref(),
            Some("4 sekundy")
        );
        shutdown();
    }
}

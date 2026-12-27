use std::io::{BufRead, BufReader, Read};
use std::os::windows::process::CommandExt;
use std::process::{Command, Stdio};
use std::sync::{OnceLock, mpsc::{self, RecvTimeoutError}};
use std::thread;
use std::time::Duration;

use super::{AtomicBool, CREATE_NO_WINDOW_FLAG, Ordering, Path, PathBuf, io};

pub(super) const ENGINE_REQUIRED: &str =
    "Konwersja audio wymaga programów FFmpeg i FFprobe z instalatora Amigi lub z jednego folderu w ścieżce systemowej.";
const LOCAL_RECORDING_INPUT: [&str; 4] = [
    "-protocol_whitelist", "file",
    "-format_whitelist",
    "wav,mp3,ogg,flac,mov,aac,aiff,asf,matroska,webm,mpegts,mpeg,caf,ape,wv,ac3,eac3,amr,amrnb,amrwb,au,dsf",
];

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) enum AudioFormat {
    Wav,
    Mp3,
    Ogg,
    Flac,
}

impl AudioFormat {
    pub(super) const FORMATS: [Self; 4] = [Self::Wav, Self::Mp3, Self::Ogg, Self::Flac];

    pub(super) fn detect(path: &Path) -> Option<Self> {
        let extension = path.extension()?.to_str()?;
        Self::FORMATS.into_iter().find(|format| format.extension().eq_ignore_ascii_case(extension))
    }

    pub(super) const fn extension(self) -> &'static str {
        match self {
            Self::Wav => "wav",
            Self::Mp3 => "mp3",
            Self::Ogg => "ogg",
            Self::Flac => "flac",
        }
    }

    pub(super) const fn label(self) -> &'static str {
        match self {
            Self::Wav => "WAV",
            Self::Mp3 => "MP3",
            Self::Ogg => "Ogg Vorbis",
            Self::Flac => "FLAC",
        }
    }

    const fn codec(self) -> &'static str {
        match self {
            Self::Wav => "pcm_s16le",
            Self::Mp3 => "libmp3lame",
            Self::Ogg => "libvorbis",
            Self::Flac => "flac",
        }
    }
}

pub(super) fn supports_input(path: &Path) -> bool {
    AudioFormat::detect(path).is_some()
        || path.extension().and_then(|extension| extension.to_str()).is_some_and(|extension| {
            ["m4a", "m4b", "mp4", "mov", "aac", "mp1", "mp2", "mpa", "mpe", "mpga", "mpeg", "mpg", "opus",
                "oga", "aif", "aiff", "aifc", "wma", "mka", "mkv", "webm", "ts", "m2ts",
                "alac", "caf", "ape", "wv", "ac3", "eac3", "amr", "au", "dsf"]
                .iter().any(|kind| extension.eq_ignore_ascii_case(kind))
        })
}

#[derive(Clone)]
pub(super) struct Engine {
    ffmpeg: PathBuf,
    ffprobe: PathBuf,
}

pub(super) struct AudioInfo {
    pub(super) duration: Option<f64>,
    channels: Option<u64>,
}

impl Engine {
    // The first call can verify the updated pair, so never call it in the window thread.
    pub(super) fn ffmpeg(&self) -> PathBuf {
        super::media_update::verified_ffmpeg_directory()
            .map_or_else(|| self.ffmpeg.clone(), |path| path.join("ffmpeg.exe"))
    }

    fn ffprobe(&self) -> PathBuf {
        super::media_update::verified_ffmpeg_directory()
            .map_or_else(|| self.ffprobe.clone(), |path| path.join("ffprobe.exe"))
    }

    // Only tells whether the tools are available. Safe in the window thread.
    pub(super) fn discover() -> Option<Self> {
        if let Some(path) = super::media_update::ffmpeg_directory() {
            return Some(Self { ffmpeg: path.join("ffmpeg.exe"), ffprobe: path.join("ffprobe.exe") });
        }
        static ENGINE: OnceLock<Option<Engine>> = OnceLock::new();
        ENGINE.get_or_init(|| {
            let search = std::env::var_os("PATH").unwrap_or_default();
            let bundled = std::env::current_exe().ok()
                .and_then(|exe| Some(exe.parent()?.join("tools").join("ffmpeg")));
            bundled.into_iter().chain(std::env::split_paths(&search)).filter(|path| path.is_absolute()).find_map(|path| {
                let ffmpeg = path.join("ffmpeg.exe");
                let ffprobe = path.join("ffprobe.exe");
                (ffmpeg.is_file() && ffprobe.is_file()).then_some(Self { ffmpeg, ffprobe })
            })
        }).clone()
    }

    pub(super) fn targets(&self, canceled: &AtomicBool) -> io::Result<Vec<AudioFormat>> {
        let mut available = Vec::new();
        let mut command = Command::new(self.ffmpeg());
        command.args(["-hide_banner", "-encoders"]);
        run(&mut command, canceled, |line| {
            let mut fields = line.split_whitespace();
            if fields.next().is_some_and(|flags| flags.starts_with('A'))
                && let Some(codec) = fields.next()
                && let Some(format) = AudioFormat::FORMATS.into_iter().find(|format| format.codec() == codec)
            {
                available.push(format);
            }
        })?;
        Ok(available)
    }

    pub(super) fn probe(&self, path: &Path, canceled: &AtomicBool) -> io::Result<AudioInfo> {
        self.probe_path(path, None, canceled)
    }

    fn probe_path(&self, path: &Path, expected: Option<AudioFormat>, canceled: &AtomicBool) -> io::Result<AudioInfo> {
        let mut command = Command::new(self.ffprobe());
        command.args(["-v", "error"]).args(LOCAL_RECORDING_INPUT);
        if let Some(format) = expected {
            command.args(["-f", format.extension()]);
        }
        command.args(["-select_streams", "a:0", "-show_entries", "stream=channels:format=duration",
            "-of", "json", "-i"]).arg(path);
        let mut json = String::new();
        run(&mut command, canceled, |line| {
            if json.len() <= 16 * 1024 {
                json.push_str(line);
                json.push('\n');
            }
        })?;
        let value: serde_json::Value = serde_json::from_str(&json).map_err(io::Error::other)?;
        let stream = value["streams"].as_array().and_then(|streams| streams.first())
            .ok_or_else(|| io::Error::other("W pliku nie ma strumienia dźwięku."))?;
        Ok(AudioInfo {
            duration: value["format"]["duration"].as_str().and_then(|text| text.parse::<f64>().ok())
                .filter(|seconds| seconds.is_finite() && *seconds > 0.0),
            channels: stream["channels"].as_u64(),
        })
    }

    pub(super) fn convert(
        &self,
        source: &Path,
        staged: &Path,
        to: AudioFormat,
        input: &AudioInfo,
        canceled: &AtomicBool,
        range: Option<super::audio_clip::Range>,
        mut progress: impl FnMut(f64),
    ) -> io::Result<()> {
        let mut command = Command::new(self.ffmpeg());
        command.args(["-nostdin", "-hide_banner", "-loglevel", "error", "-nostats",
            "-n", "-progress", "pipe:1"]).args(LOCAL_RECORDING_INPUT);
        if let Some(range) = range {
            command.arg("-ss").arg(format!("{:.3}", range.start as f64 / 1000.0));
        }
        command.arg("-i").arg(source);
        if let Some(range) = range {
            command.arg("-t").arg(format!("{:.3}", range.length() as f64 / 1000.0));
        }
        command.args(["-map", "0:a:0", "-vn", "-sn", "-dn", "-c:a", to.codec()]);
        if to == AudioFormat::Mp3 {
            command.args(["-q:a", "2"]);
            if input.channels.is_some_and(|channels| channels > 2) {
                command.args(["-ac", "2"]);
            }
        }
        if to == AudioFormat::Ogg {
            command.args(["-q:a", "5"]);
        }
        command.args(["-f", to.extension()]).arg(staged);
        run(&mut command, canceled, |line| {
            if let Some(micros) = line.strip_prefix("out_time_us=").and_then(|value| value.parse::<u64>().ok()) {
                progress(micros as f64 / 1_000_000.0);
            }
        })?;
        if self.probe_path(staged, Some(to), canceled)?.duration.is_none() {
            return Err(io::Error::other("Nie udało się potwierdzić czasu trwania wyniku."));
        }
        Ok(())
    }
}

fn run(command: &mut Command, canceled: &AtomicBool, mut receive: impl FnMut(&str)) -> io::Result<()> {
    if canceled.load(Ordering::Acquire) {
        return Err(io::ErrorKind::Interrupted.into());
    }

    let mut child = command.creation_flags(CREATE_NO_WINDOW_FLAG)
        .stdin(Stdio::null()).stdout(Stdio::piped()).stderr(Stdio::piped()).spawn()?;
    let stdout = child.stdout.take().unwrap();
    let stderr = child.stderr.take().unwrap();
    let (sender, receiver) = mpsc::sync_channel(64);
    let stdout_reader = thread::spawn(move || {
        for line in BufReader::new(stdout).lines().map_while(Result::ok) {
            if sender.send(line).is_err() {
                break;
            }
        }
    });
    let stderr_reader = thread::spawn(move || -> io::Result<Vec<u8>> {
        let mut stderr = BufReader::new(stderr);
        let mut details = Vec::new();
        stderr.by_ref().take(8192).read_to_end(&mut details)?;
        io::copy(&mut stderr, &mut io::sink())?;
        Ok(details)
    });
    let status = loop {
        if canceled.load(Ordering::Acquire) {
            let _ = child.kill();
            let _ = child.wait();
            break Err(io::ErrorKind::Interrupted.into());
        }
        match receiver.recv_timeout(Duration::from_millis(50)) {
            Ok(line) => receive(&line),
            Err(RecvTimeoutError::Disconnected) => thread::sleep(Duration::from_millis(25)),
            Err(RecvTimeoutError::Timeout) => {}
        }
        match child.try_wait() {
            Ok(Some(status)) => {
                for line in receiver.iter() {
                    receive(&line);
                }
                break Ok(status);
            }
            Ok(None) => {}
            Err(error) => {
                let _ = child.kill();
                let _ = child.wait();
                break Err(error);
            }
        }
    };
    drop(receiver);
    let _ = stdout_reader.join();
    let details = stderr_reader.join().ok().and_then(Result::ok).unwrap_or_default();
    if status?.success() {
        Ok(())
    } else {
        let details = String::from_utf8_lossy(&details);
        let message = details.lines().find(|line| !line.trim().is_empty())
            .map_or_else(|| "FFmpeg lub FFprobe zakończył pracę z błędem.".to_owned(),
                |line| format!("FFmpeg lub FFprobe zgłosił błąd. {line}"));
        Err(io::Error::other(message))
    }
}

#[path = "audio_cut.rs"]
pub(super) mod cut;

//! F3 edits only regular local files. The original is retained, including all metadata.
use super::{Engine, LOCAL_RECORDING_INPUT, run};
use crate::{
    audio_clip::Range,
    transfer_io::{self, LocalPathState},
};
use std::{
    fs, io,
    path::{Path, PathBuf},
    process::Command,
    sync::atomic::{AtomicBool, Ordering},
};

fn format(path: &Path) -> Option<(&'static str, &'static str)> {
    Some(
        match path.extension()?.to_str()?.to_ascii_lowercase().as_str() {
            "mp3" => ("mp3", "libmp3lame"),
            "flac" => ("flac", "flac"),
            "wav" => ("wav", "pcm_s16le"),
            "ogg" | "oga" => ("ogg", "libvorbis"),
            "opus" => ("opus", "libopus"),
            "m4a" => ("ipod", "aac"),
            "aif" | "aiff" => ("aiff", "pcm_s16be"),
            "wma" => ("asf", "wmav2"),
            _ => return None,
        },
    )
}

pub(crate) fn source_version(path: &Path) -> Option<LocalPathState> {
    format(path)?;
    Engine::discover()?;
    LocalPathState::regular_file(path)
        .ok()
        .flatten()
        .filter(LocalPathState::supports_undo)
}

fn check_source(path: &Path, expected: &LocalPathState) -> io::Result<()> {
    if LocalPathState::regular_file(path)?.as_ref() != Some(expected) {
        return Err(io::Error::other(
            "Nagranie zmieniło się. Otwórz je ponownie i zaznacz fragment.",
        ));
    }
    Ok(())
}

fn render(
    engine: &Engine,
    path: &Path,
    output: &Path,
    range: Range,
    cancel: &AtomicBool,
    mut progress: impl FnMut(u8),
) -> io::Result<()> {
    let (container, mut codec) =
        format(path).ok_or_else(|| io::Error::other("Nieobsługiwany format nagrania."))?;
    let mut probe = Command::new(engine.ffprobe());
    probe.args(["-v","error"]).args(LOCAL_RECORDING_INPUT)
        .args(["-show_entries","stream=codec_name,codec_type,channels,bits_per_raw_sample:stream_disposition=attached_pic:chapter=id:format=duration",
            "-of","json","-i"]).arg(path);
    let mut json = String::new();
    run(&mut probe, cancel, |line| {
        if json.len() < 65536 {
            json.push_str(line)
        }
    })?;
    let data: serde_json::Value = serde_json::from_str(&json).map_err(io::Error::other)?;
    let streams = data["streams"]
        .as_array()
        .ok_or_else(|| io::Error::other("Brak ścieżki audio."))?;
    let mut tracks = streams.iter().filter(|s| s["codec_type"] == "audio");
    let track = tracks
        .next()
        .ok_or_else(|| io::Error::other("Brak ścieżki audio."))?;
    let art = streams
        .iter()
        .filter(|s| s["disposition"]["attached_pic"] == 1)
        .count();
    if tracks.next().is_some()
        || streams.len() != 1 + art
        || data["chapters"].as_array().is_some_and(|c| !c.is_empty())
    {
        return Err(io::Error::other(
            "Wycinanie wymaga jednej ścieżki audio bez rozdziałów i filmu.",
        ));
    }
    let duration = data["format"]["duration"]
        .as_str()
        .and_then(|v| v.parse::<f64>().ok())
        .filter(|t| t.is_finite() && *t > 0.0)
        .ok_or_else(|| io::Error::other("Nieznany czas nagrania."))?;
    let (start, end) = (range.start as f64 / 1000., range.end as f64 / 1000.);
    let remaining = duration - (end - start);
    if end <= start || end > duration + 0.1 || start >= duration || remaining < 0.05 {
        return Err(io::Error::other(
            "Zaznaczenie wykracza poza nagranie lub nie pozostawia dźwięku.",
        ));
    }
    let original = track["codec_name"].as_str().unwrap_or("");
    if matches!(container, "wav" | "aiff") && original.starts_with("pcm_") {
        codec = original;
    } else if original == "alac" && container == "ipod" {
        codec = "alac";
    } else if original == "opus" && container == "ogg" {
        codec = "libopus";
    }
    let filter = if range.start == 0 {
        format!("atrim=start={end:.3},asetpts=PTS-STARTPTS")
    } else {
        format!(
            "asplit=2[a][b];[a]atrim=end={start:.3},asetpts=PTS-STARTPTS[l];[b]atrim=start={end:.3},asetpts=PTS-STARTPTS[r];[l][r]concat=n=2:v=0:a=1"
        )
    };
    let mut cmd = Command::new(engine.ffmpeg());
    cmd.args([
        "-nostdin",
        "-hide_banner",
        "-loglevel",
        "error",
        "-xerror",
        "-n",
        "-nostats",
        "-progress",
        "pipe:1",
    ])
    .args(LOCAL_RECORDING_INPUT)
    .arg("-i")
    .arg(path)
    .args([
        "-map",
        "0:a:0",
        "-map_metadata",
        "0",
        "-af",
        &format!("asetpts=PTS-STARTPTS,{filter}"),
        "-c:a",
        codec,
    ]);
    if art > 0 {
        cmd.args([
            "-map",
            "0:v?",
            "-c:v",
            "copy",
            "-disposition:v",
            "attached_pic",
        ]);
    }
    match codec {
        "libmp3lame" => {
            cmd.args(["-q:a", "2"]);
        }
        "libvorbis" => {
            cmd.args(["-q:a", "5"]);
        }
        "aac" | "libopus" | "wmav2" => {
            cmd.args(["-b:a", "192k"]);
        }
        _ => {}
    }
    cmd.args(["-f", container]).arg(output);
    run(&mut cmd, cancel, |line| {
        if let Some(t) = line
            .strip_prefix("out_time_us=")
            .and_then(|s| s.parse::<u64>().ok())
        {
            progress(((t as f64 / (remaining * 10000.0)) as u8).min(99));
        }
    })?;
    let result = engine.probe(output, cancel)?;
    if result.channels != track["channels"].as_u64()
        || !result
            .duration
            .is_some_and(|t| (t - remaining).abs() <= 0.15)
    {
        return Err(io::Error::other(
            "Nie potwierdzono poprawnej długości lub liczby kanałów po wycięciu.",
        ));
    }
    Ok(())
}

fn sibling(path: &Path, suffix: &str, n: u32) -> io::Result<PathBuf> {
    let label = if n == 1 {
        format!(" - {suffix}")
    } else {
        format!(" - {suffix} ({n})")
    };
    Ok(path.with_file_name(transfer_io::filename_with_suffix(
        path.file_stem()
            .ok_or_else(|| io::Error::other("Brak nazwy pliku."))?,
        &label,
        path.extension(),
    )?))
}

pub(crate) enum ResultFile {
    Edited(PathBuf),
    Copy(PathBuf),
}

pub(crate) fn remove(
    path: &Path,
    expected: &LocalPathState,
    range: Range,
    cancel: &AtomicBool,
    progress: impl FnMut(u8),
) -> io::Result<ResultFile> {
    let engine = Engine::discover().ok_or_else(|| io::Error::other(super::ENGINE_REQUIRED))?;
    check_source(path, expected)?;
    let parent = path
        .parent()
        .ok_or_else(|| io::Error::other("Brak folderu nagrania."))?;
    let directory = LocalPathState::read(parent)?;
    let stage = tempfile::Builder::new()
        .prefix(".amiga-audio-")
        .tempdir_in(parent)?;
    let output = stage.path().join("audio");
    render(&engine, path, &output, range, cancel, progress)?;
    fs::OpenOptions::new()
        .write(true)
        .open(&output)?
        .sync_all()?;
    check_source(path, expected)?;
    let mut copy = fs::metadata(path)?.permissions().readonly();
    for n in 1..=999 {
        if cancel.load(Ordering::Acquire) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        if !copy {
            let backup = sibling(path, "przed edycją", n)?;
            if transfer_io::path_exists(&backup)? {
                continue;
            }
            match transfer_io::rename_checked_for_undo(path, &backup, expected, &directory) {
                Ok(()) => {
                    if let Err(error) = transfer_io::rename_new(&output, path) {
                        if transfer_io::rename_new(&backup, path).is_err() {
                            return Err(io::Error::other(format!(
                                "Oryginał zachowano w {}. {error}",
                                backup.display()
                            )));
                        }
                        return Err(error);
                    }
                    return Ok(ResultFile::Edited(backup));
                }
                Err(e) if e.kind() == io::ErrorKind::AlreadyExists => continue,
                Err(e) if matches!(e.raw_os_error(), Some(5 | 32 | 33)) => {
                    check_source(path, expected)?;
                    copy = true;
                }
                Err(e) => return Err(e),
            }
        }
        let target = sibling(path, "po edycji", n)?;
        match transfer_io::rename_new(&output, &target) {
            Ok(()) => return Ok(ResultFile::Copy(target)),
            Err(e) if e.kind() == io::ErrorKind::AlreadyExists => continue,
            Err(e) => return Err(e),
        }
    }
    Err(io::Error::other("Nie ma wolnej nazwy kopii nagrania."))
}

#[cfg(test)]
mod tests {
    use super::*;
    fn tone(path: &Path) {
        let engine = Engine::discover().unwrap();
        let mut cmd = Command::new(engine.ffmpeg());
        cmd.args([
            "-v",
            "error",
            "-f",
            "lavfi",
            "-i",
            "sine=frequency=550:duration=3",
        ])
        .arg(path);
        run(&mut cmd, &AtomicBool::new(false), |_| {}).unwrap();
    }
    #[test]
    #[ignore = "requires FFmpeg and FFprobe"]
    fn audio_cut_formats_and_boundaries() {
        let dir = tempfile::tempdir().unwrap();
        for ext in ["wav", "mp3", "ogg", "flac", "opus", "m4a", "aiff", "wma"] {
            let path = dir.path().join(format!("Próba ą.{ext}"));
            tone(&path);
            let original = fs::read(&path).unwrap();
            let cancel = AtomicBool::new(false);
            for (start, end) in [(1000, 2000), (0, 400)] {
                let version = source_version(&path).unwrap();
                let ResultFile::Edited(backup) =
                    remove(&path, &version, Range { start, end }, &cancel, |_| {})
                        .unwrap_or_else(|e| panic!("{ext}: {e}"))
                else {
                    panic!("copy only")
                };
                if start == 1000 {
                    assert_eq!(fs::read(backup).unwrap(), original);
                }
                assert!(remove(&path, &version, Range { start, end }, &cancel, |_| {}).is_err());
            }
            assert_eq!(
                fs::read(sibling(&path, "przed edycją", 1).unwrap()).unwrap(),
                original
            );
        }
    }

    #[test]
    #[ignore = "requires FFmpeg and FFprobe"]
    fn audio_cut_guards() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("test.wav");
        tone(&path);
        let before = fs::read(&path).unwrap();
        let ver = source_version(&path).unwrap();
        for (start, end, canceled) in [
            (0, 3000, false),
            (700, 500, false),
            (400, 900, true),
            (1, 5000, false),
        ] {
            assert!(
                remove(
                    &path,
                    &ver,
                    Range { start, end },
                    &AtomicBool::new(canceled),
                    |_| {}
                )
                .is_err()
            );
            assert_eq!(fs::read(&path).unwrap(), before);
        }
        let cancel = AtomicBool::new(false);
        remove(
            &path,
            &ver,
            Range {
                start: 2000,
                end: 3000,
            },
            &cancel,
            |_| {},
        )
        .unwrap();
        assert!(
            (Engine::discover()
                .unwrap()
                .probe(&path, &cancel)
                .unwrap()
                .duration
                .unwrap()
                - 2.)
                .abs()
                < 0.01
        );
    }

    #[test]
    #[ignore = "requires FFmpeg and FFprobe"]
    fn audio_cut_locked_original_and_sample_order() {
        use std::os::windows::fs::OpenOptionsExt;
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("próba.wav");
        tone(&path);
        let mut bytes = fs::read(&path).unwrap();
        let pcm = bytes.windows(4).position(|w| w == b"data").unwrap() + 8;
        let second = 44100 * 2;
        assert_eq!(bytes.len() - pcm, second * 3);
        bytes[pcm..pcm + second].fill(0x11);
        bytes[pcm + second..pcm + 2 * second].fill(0x22);
        bytes[pcm + 2 * second..].fill(0x33);
        fs::write(&path, &bytes).unwrap();
        let state = source_version(&path).unwrap();
        let _lock = fs::OpenOptions::new()
            .read(true)
            .share_mode(1)
            .open(&path)
            .unwrap();
        let ResultFile::Copy(copy) = remove(
            &path,
            &state,
            Range {
                start: 1000,
                end: 2000,
            },
            &AtomicBool::new(false),
            |_| {},
        )
        .unwrap() else {
            panic!("expected separate copy")
        };
        assert_eq!(fs::read(&path).unwrap(), bytes);
        let result = fs::read(&copy).unwrap();
        let data = result.windows(4).position(|w| w == b"data").unwrap() + 8;
        assert_eq!(result.len() - data, second * 2);
        assert!(result[data..data + second].iter().all(|&b| b == 0x11));
        assert!(result[data + second..].iter().all(|&b| b == 0x33));
    }
}

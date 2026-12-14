use super::audio_conversion::{AudioFormat, Engine};
use super::command_picker::{self, Entry, Mode, Target};
use super::shortcut_bindings::KeyChord;
use super::transfer_io::WorkingFile;
use super::*;
use windows_sys::Win32::UI::Controls::Dialogs::{CommDlgExtendedError, GetSaveFileNameW};

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Point {
    Start,
    End,
}

impl Point {
    pub fn label(self) -> &'static str {
        match self {
            Self::Start => "Początek fragmentu",
            Self::End => "Koniec fragmentu",
        }
    }

    fn missing(self) -> &'static str {
        match self {
            Self::Start => "Ustaw początek fragmentu klawiszem I.",
            Self::End => "Ustaw koniec fragmentu klawiszem O.",
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Command {
    Prepare,
    Mark(Point),
    Jump(Point),
    Save,
    Cut,
    Clear,
}

impl Command {
    pub const ALL: [Self; 8] = [
        Self::Prepare,
        Self::Mark(Point::Start), Self::Mark(Point::End),
        Self::Jump(Point::Start), Self::Jump(Point::End), Self::Save, Self::Cut, Self::Clear,
    ];

    pub fn label(self) -> &'static str {
        match self {
            Self::Prepare => "Przygotuj nagranie do zaznaczania",
            Self::Mark(Point::Start) => "Ustaw początek fragmentu",
            Self::Mark(Point::End) => "Ustaw koniec fragmentu",
            Self::Jump(Point::Start) => "Przejdź do początku fragmentu",
            Self::Jump(Point::End) => "Przejdź do końca fragmentu",
            Self::Save => "Zapisz fragment audio…",
            Self::Cut => "Wytnij fragment z nagrania i zachowaj oryginał…",
            Self::Clear => "Wyczyść granice fragmentu",
        }
    }

    pub fn chord(self) -> Option<KeyChord> {
        Some(match self {
            Self::Prepare | Self::Clear => return None,
            Self::Mark(Point::Start) => KeyChord::new(b'I'.into(), Modifiers::NONE),
            Self::Mark(Point::End) => KeyChord::new(b'O'.into(), Modifiers::NONE),
            Self::Jump(Point::Start) => KeyChord::new(b'I'.into(), Modifiers::SHIFT),
            Self::Jump(Point::End) => KeyChord::new(b'O'.into(), Modifiers::SHIFT),
            Self::Cut => KeyChord::new(b'X'.into(), Modifiers::CONTROL),
            Self::Save => KeyChord::new(b'S'.into(), Modifiers::CONTROL),
        })
    }

    pub fn from_chord(chord: KeyChord) -> Option<Self> {
        Self::ALL.into_iter().find(|action| action.chord() == Some(chord))
    }

    pub fn caption(self) -> String {
        self.chord().and_then(KeyChord::label)
            .map_or_else(|| self.label().into(), |key| format!("{key} – {}", self.label()))
    }

    pub fn unavailable(self, clip: &Selection, can_seek: bool, can_prepare: bool) -> Option<&'static str> {
        match self {
            Self::Prepare if !can_prepare => Some("Polecenie dotyczy nagrań z serwera o znanym rozmiarze."),
            Self::Mark(_) | Self::Jump(_) if can_prepare => Some("Wybierz „Przygotuj nagranie do zaznaczania” w menu Fragment."),
            Self::Mark(_) | Self::Jump(_) if !can_seek => Some("Uruchom odtwarzanie, aby ustawiać granice fragmentu i do nich przechodzić."),
            Self::Jump(point) if clip.position(point).is_none() => Some(point.missing()),
            Self::Cut if clip.edit_version.is_none() =>
                Some("Wycinanie wymaga obsługiwanego pliku lokalnego oraz FFmpeg i FFprobe."),
            Self::Save | Self::Cut => clip.range().err(),
            Self::Clear if clip.start.is_none() && clip.end.is_none() => Some("Fragment nie ma ustawionych granic."),
            _ => None,
        }
    }
}

#[derive(Default)]
pub(super) struct Selection {
    start: Option<u64>,
    end: Option<u64>,
    file: PlaybackFile,
    pub(super) edit_version: Option<transfer_io::LocalPathState>,
}

pub(super) type PlaybackFile = Arc<Mutex<Option<Arc<WorkingFile>>>>;

impl Selection {
    pub fn file_slot(&self) -> PlaybackFile {
        Arc::clone(&self.file)
    }

    pub fn file(&self) -> Option<Arc<WorkingFile>> {
        self.file.lock().unwrap_or_else(std::sync::PoisonError::into_inner).clone()
    }

    pub fn clear(&mut self) {
        self.start = None;
        self.end = None;
        self.file.lock().unwrap_or_else(std::sync::PoisonError::into_inner).take();
    }

    pub fn position(&self, point: Point) -> Option<u64> {
        match point {
            Point::Start => self.start,
            Point::End => self.end,
        }
    }

    pub fn mark(&mut self, point: Point, millis: u64) -> Result<String, &'static str> {
        match point {
            Point::Start if self.end.is_some_and(|end| millis >= end) => {
                return Err("Początek fragmentu musi znajdować się przed jego końcem.");
            }
            Point::End if self.start.is_some_and(|start| millis <= start) => {
                return Err("Koniec fragmentu musi znajdować się po jego początku.");
            }
            Point::Start => self.start = Some(millis),
            Point::End => self.end = Some(millis),
        }
        let mut speech = format!("{} {}", point.label(), clock(millis));
        if let Ok(range) = self.range() {
            speech.push_str(&format!(". Długość {}", clock(range.length())));
        }
        Ok(speech)
    }

    pub fn range(&self) -> Result<Range, &'static str> {
        Ok(Range {
            start: self.start.ok_or_else(|| Point::Start.missing())?,
            end: self.end.ok_or_else(|| Point::End.missing())?,
        })
    }
}

#[derive(Clone, Copy)]
pub(super) struct Range {
    pub start: u64,
    pub end: u64,
}

impl Range {
    pub fn length(self) -> u64 {
        self.end - self.start
    }
}

pub(super) fn clock(millis: u64) -> String {
    let seconds = media_window::time(millis / 1000);
    if millis % 1000 == 0 { seconds } else { format!("{seconds},{:03}", millis % 1000) }
}

pub(super) struct Export {
    pub input: Arc<WorkingFile>,
    pub original: PathBuf,
    pub initial_folder: Option<PathBuf>,
    pub range: Range,
}

pub(super) unsafe fn export(owner: HWND, export: Export, nvda: &NvdaController) -> io::Result<()> {
    let Export { input, original, initial_folder, range } = export;
    let engine = Engine::discover().ok_or_else(|| io::Error::other(audio_conversion::ENGINE_REQUIRED))?;
    if !audio_conversion::supports_input(&original) {
        return Err(io::Error::other("Format źródłowy nagrania nie jest obsługiwany."));
    }
    let matching_output = AudioFormat::detect(&original);
    let summary = format!("Od {} do {}. Długość {}.", clock(range.start), clock(range.end), clock(range.length()));
    let inspect = engine.clone();
    let inspected_file = Arc::clone(&input);
    let prepared = run_read_only_worker(owner, "Sprawdzanie nagrania", vec![summary.clone()], nvda, move |canceled| {
        Ok::<_, io::Error>((inspect.probe(&inspected_file.path, canceled)?, inspect.targets(canceled)?))
    })?;
    let Some(prepared) = prepared else { return Ok(()); };
    let (info, formats) = prepared?;
    if info.duration.is_some_and(|length| range.start as f64 / 1000.0 >= length || range.end as f64 / 1000.0 > length + 0.25) {
        return Err(io::Error::other("Granice fragmentu wykraczają poza odczytaną długość nagrania."));
    }
    if formats.is_empty() {
        return Err(io::Error::other("FFmpeg nie udostępnia obsługiwanych formatów zapisu fragmentu."));
    }
    let entries: Vec<_> = formats.iter().enumerate().map(|(index, format)| Entry {
        target: Target::Choice(index),
        label: if Some(*format) == matching_output { format!("{} (format nagrania)", format.label()) } else { format.label().into() },
        search_name: None,
    }).collect();
    let preferred = formats.iter().position(|&format| Some(format) == matching_output).unwrap_or(0);
    nvda.speak_non_interrupting(&summary);
    let selected = command_picker::show_at(owner, Mode::AudioClipFormats, &entries, Some(Target::Choice(preferred)), nvda)
        .map_err(io::Error::other)?;
    let Some(Target::Choice(choice)) = selected else { return Ok(()); };
    let format = formats[choice];
    let Some(destination) = choose_destination(owner, &original, initial_folder.as_deref(), format)? else { return Ok(()); };
    let output_name = display_name(&destination);
    run_progress_dialog(
        owner,
        "Zapisywanie fragmentu audio",
        vec![summary.clone(), output_name.clone()],
        Some(nvda),
        ProgressDialogOptions::file_transfer(),
        move |window, sender, canceled, _| {
            let mut last_percent = 0;
            let work = transfer_io::stage_converted_file(&destination, false, &canceled, |staged| {
                engine.convert(&input.path, staged, format, &info, &canceled, Some(range), |elapsed| {
                    let percent = (elapsed * 100_000.0 / range.length() as f64).clamp(0.0, 99.0) as u8;
                    if percent > last_percent {
                        last_percent = percent;
                        let _ = sender.send(ProgressEvent::Measured(
                            vec![summary.clone(), output_name.clone(), format!("Postęp: {percent} procent")],
                            Some(percent),
                        ));
                        unsafe { PostMessageW(window, WM_PROGRESS_EVENT, 0, 0); }
                    }
                })
            });
            let (outcome, speech) = match work {
                Ok(_) => (WorkerOutcome::Success, format!("Zapisano fragment {output_name}.")),
                Err(error) if canceled.load(Ordering::Acquire) && is_canceled_io_error(&error) =>
                    (WorkerOutcome::Canceled, "Anulowano zapis fragmentu.".into()),
                Err(error) => {
                    let message = format!("Nie udało się zapisać fragmentu. {error}");
                    (WorkerOutcome::Error(message.clone()), message)
                }
            };
            let _ = sender.send(ProgressEvent::Finished { lines: vec![speech.clone()], speech, outcome });
            unsafe { PostMessageW(window, WM_PROGRESS_EVENT, 0, 0); }
        },
    )?;
    Ok(())
}

unsafe fn choose_destination(
    owner: HWND, original: &Path, initial_folder: Option<&Path>, format: AudioFormat,
) -> io::Result<Option<PathBuf>> {
    let stem = original.file_stem().unwrap_or_else(|| OsStr::new("Nagranie"));
    let suggestion = |stem| transfer_io::filename_with_suffix(stem, " - fragment", Some(OsStr::new(format.extension())));
    let name = suggestion(stem)?;
    let name = if file_apps::validate_filename(&name.to_string_lossy()).is_ok() {
        name
    } else {
        suggestion(OsStr::new(&sanitize_file_component(&stem.to_string_lossy())))?
    };
    let name = path_wide(Path::new(&name));
    let mut file = vec![0u16; 32768];
    if name.len() > file.len() {
        return Err(io::Error::other("Nazwa wynikowa jest za długa."));
    }
    file[..name.len()].copy_from_slice(&name);
    let title = wide("Zapisz fragment audio");
    let filter = wide(&format!("{}\0*.{}\0\0", format.label(), format.extension()));
    let extension = wide(format.extension());
    let initial_dir = initial_folder.map(path_wide);
    let mut dialog = OPENFILENAMEW {
        lStructSize: std::mem::size_of::<OPENFILENAMEW>() as u32,
        hwndOwner: owner,
        lpstrFilter: filter.as_ptr(),
        nFilterIndex: 1,
        lpstrFile: file.as_mut_ptr(),
        nMaxFile: file.len() as u32,
        lpstrInitialDir: initial_dir.as_ref().map_or_else(null, |dir| dir.as_ptr()),
        lpstrTitle: title.as_ptr(),
        lpstrDefExt: extension.as_ptr(),
        Flags: OFN_EXPLORER | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR,
        ..std::mem::zeroed()
    };
    if GetSaveFileNameW(&mut dialog) == 0 {
        return if CommDlgExtendedError() == 0 { Ok(None) } else { Err(io::Error::other("Nie udało się otworzyć wyboru miejsca zapisu.")) };
    }
    let length = file.iter().position(|&unit| unit == 0).unwrap_or(file.len());
    use std::os::windows::ffi::OsStringExt;
    let path = PathBuf::from(std::ffi::OsString::from_wide(&file[..length]));
    if AudioFormat::detect(&path) != Some(format) {
        return Err(io::Error::other(format!("Użyj rozszerzenia .{} dla wybranego formatu.", format.extension())));
    }
    Ok(Some(path))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn selection_commands_require_their_point_and_preserve_a_valid_range() {
        let mut clip = Selection::default();
        assert!(Command::Mark(Point::Start).unavailable(&clip, false, false).is_some());
        assert!(Command::Save.unavailable(&clip, true, false).is_some());
        assert!(clip.mark(Point::End, 2100).is_ok());
        assert_eq!(clip.mark(Point::Start, 525), Ok("Początek fragmentu 0:00,525. Długość 0:01,575".into()));
        assert!(clip.mark(Point::End, 525).is_err());
        assert!(clip.mark(Point::Start, 2101).is_err());
        assert_eq!(clip.range().unwrap().length(), 1575);
        assert!(Command::Save.unavailable(&clip, false, false).is_none());
        assert!(Command::Jump(Point::End).unavailable(&clip, true, false).is_none());
        for action in Command::ALL {
            if let Some(chord) = action.chord() {
                assert!(Command::from_chord(chord) == Some(action));
            }
        }
    }

    #[test]
    fn streamed_files_offer_preparation_and_captured_clips_hold_a_temporary_input() {
        let mut clip = Selection::default();
        assert!(Command::Prepare.unavailable(&clip, false, true).is_none());
        assert!(Command::Prepare.unavailable(&clip, true, false).is_some());
        assert!(Command::Mark(Point::Start).unavailable(&clip, false, true)
            .is_some_and(|reason| reason.contains(Command::Prepare.label())));
        let path = unique_temp_file_path("AmigaFmTests", "fragment.wav").unwrap();
        fs::write(&path, b"example captured audio").unwrap();
        let slot = clip.file_slot();
        *slot.lock().unwrap() = Some(Arc::new(WorkingFile { path: path.clone(), temporary: true }));
        clip.mark(Point::Start, 200).unwrap();
        clip.mark(Point::End, 600).unwrap();
        let export = clip.file().unwrap();
        clip.clear();
        assert!(path.exists());
        assert!(clip.file().is_none() && clip.range().is_err());
        drop(export);
        assert!(!path.exists());
    }
}

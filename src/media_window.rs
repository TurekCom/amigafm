use super::*;
use super::audio_clip::{self, Command as ClipCommand, Point as ClipPoint};
use super::document_preview::{self, Format};
use super::shortcut_bindings::KeyChord;
use super::text_decoding::decode;
use windows_sys::Win32::Graphics::Gdi::DEFAULT_GUI_FONT;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
    IsWindowEnabled, VK_END, VK_ESCAPE, VK_F1, VK_F3, VK_HOME, VK_LEFT, VK_OEM_COMMA, VK_OEM_PERIOD, VK_RETURN, VK_RIGHT,
    VK_SPACE, VK_TAB,
};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    BM_CLICK, BM_GETCHECK, BM_SETCHECK, BN_CLICKED, BS_AUTOCHECKBOX, CREATESTRUCTW, ES_AUTOHSCROLL, ES_AUTOVSCROLL, ES_MULTILINE, ES_READONLY,
    IsChild, IsWindow, KillTimer, SW_SHOW, SetTimer, WM_SETFONT, WM_SYSKEYDOWN, WM_TIMER, WS_HSCROLL,
};

const CLASS: &str = "AmigaFmFilePreview";
const PLAY: u16 = 3701;
const STOP: u16 = 3702;
const BACK: u16 = 3703;
const FORWARD: u16 = 3704;
const POSITION: u16 = 3705;
const CLOSE: u16 = 3706;
const TEXT_FIELD: u16 = 3707;
const SHORTCUTS: u16 = 3708;
const AUDIO_ANNOUNCEMENTS: u16 = 3709;
const CONVERT_PREVIEW: u16 = 3740;
const TAGS:u16=3750;
const TAG_CHORD:KeyChord=KeyChord::new(b'E' as u16,Modifiers::CONTROL);
fn tag_shortcut(bindings:&shortcut_bindings::Bindings)->&'static str{
 match bindings.action_for_key(b'E' as u16,Modifiers::CONTROL){
 Some(PanelAction::CommandPalette|PanelAction::ConvertDocument)=>"",
 _=>audio_tags::KEY
 }
}
const CLIP_MENU: u16 = 3741;
const CLIP_START_POSITION: u32 = WM_APP + 41;
const CLIP_END_POSITION: u32 = WM_APP + 42;
pub(super) const AUDIO_ANNOUNCEMENTS_LABEL: &str = "Odczytuj komunikaty odtwarzacza";
const TIMER: usize = 1;
pub(super) const TEXT_LIMIT: usize = 256 * 1024;
const TEXT_FIELD_NAME: &str = "Treść pliku";
const SUDO_TEXT_END: &[u8] = b"AMIGAFM_TEXT_END\0";

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum Transport {
    PauseOrResume,
    Seek(i32),
    SeekPercent(u8),
    SeekBeforeEnd(u64),
    SeekMillis(u64),
    ChangeRate(i16),
    ResetRate,
    TimeElapsed,
    TimeRemaining,
    TimeTotal,
    Stop,
}

impl Transport {
    pub(super) fn available(self, state: &Snapshot) -> bool {
        match self {
            Self::Seek(_) | Self::SeekPercent(_) | Self::SeekBeforeEnd(_) | Self::SeekMillis(_) => state.can_seek,
            Self::ChangeRate(_) | Self::ResetRate => state.rate.is_some(),
            Self::PauseOrResume => state.can_pause,
            Self::TimeElapsed => state.position.is_some(),
            Self::TimeRemaining => state.position.is_some() && state.duration.is_some(),
            Self::TimeTotal => state.duration.is_some(),
            Self::Stop => matches!(state.status, PlaybackStatus::Loading | PlaybackStatus::Playing | PlaybackStatus::Paused),
        }
    }
}

const LEFT_ALT_CONTROL: Modifiers = Modifiers { alt: true, ..Modifiers::CONTROL };
const CONTROL_SHIFT: Modifiers = Modifiers { shift: true, ..Modifiers::CONTROL };
const HELP_CHORD: KeyChord = KeyChord::new(VK_F1, Modifiers::NONE);
const PLAY_CHORD: KeyChord = KeyChord::new(VK_SPACE, Modifiers::NONE);
const BACKGROUND_CHORD: KeyChord = KeyChord::new(VK_F3, Modifiers::SHIFT);
const ANNOUNCEMENTS_CHORD: KeyChord = KeyChord::new(b'M' as u16, CONTROL_SHIFT);
const CLIP_HELP_CHORD: KeyChord = KeyChord::new(VK_F1, Modifiers::CONTROL);
const AUDIO_SHORTCUTS: [(KeyChord, Transport, &str); 16] = [
    (KeyChord::new(VK_LEFT, Modifiers::NONE), Transport::Seek(-5), "cofnij o 5 sekund"),
    (KeyChord::new(VK_RIGHT, Modifiers::NONE), Transport::Seek(5), "przewiń o 5 sekund"),
    (KeyChord::new(VK_LEFT, Modifiers::CONTROL), Transport::Seek(-30), "cofnij o 30 sekund"),
    (KeyChord::new(VK_RIGHT, Modifiers::CONTROL), Transport::Seek(30), "przewiń o 30 sekund"),
    (KeyChord::new(VK_LEFT, Modifiers::SHIFT), Transport::Seek(-60), "cofnij o minutę"),
    (KeyChord::new(VK_RIGHT, Modifiers::SHIFT), Transport::Seek(60), "przewiń o minutę"),
    (KeyChord::new(VK_LEFT, LEFT_ALT_CONTROL), Transport::Seek(-300), "cofnij o 5 minut"),
    (KeyChord::new(VK_RIGHT, LEFT_ALT_CONTROL), Transport::Seek(300), "przewiń o 5 minut"),
    (KeyChord::new(VK_OEM_COMMA, Modifiers::SHIFT), Transport::ChangeRate(-10), "zmniejsz prędkość"),
    (KeyChord::new(VK_OEM_PERIOD, Modifiers::SHIFT), Transport::ChangeRate(10), "zwiększ prędkość"),
    (KeyChord::new(VK_OEM_PERIOD, Modifiers::CONTROL), Transport::ResetRate, "przywróć normalną prędkość"),
    (KeyChord::new(b'E' as u16, CONTROL_SHIFT), Transport::TimeElapsed, "odczytaj czas od początku"),
    (KeyChord::new(b'R' as u16, CONTROL_SHIFT), Transport::TimeRemaining, "odczytaj czas do końca"),
    (KeyChord::new(b'T' as u16, CONTROL_SHIFT), Transport::TimeTotal, "odczytaj długość nagrania"),
    (KeyChord::new(VK_HOME, Modifiers::NONE), Transport::SeekPercent(0), "skocz na początek nagrania"),
    (KeyChord::new(VK_END, Modifiers::NONE), Transport::SeekBeforeEnd(30), "skocz 30 sekund przed końcem"),
];

pub(super) const BACKGROUND_TRANSPORTS: [Transport; 7] = [
    Transport::PauseOrResume, Transport::Seek(-30), Transport::Seek(30), Transport::Seek(-60),
    Transport::Seek(60), Transport::Seek(-300), Transport::Seek(300),
];

fn audio_transport(key: u16, modifiers: Modifiers, left_alt: bool) -> Option<Transport> {
    if modifiers.alt && !left_alt {
        return None;
    }
    if modifiers == Modifiers::NONE && (0x30..=0x39).contains(&key) {
        return Some(Transport::SeekPercent((key as u8 - b'0') * 10));
    }
    let chord = KeyChord::new(key, modifiers);
    AUDIO_SHORTCUTS.iter().find_map(|&(binding, command, _)| (binding == chord).then_some(command))
}

fn shortcut_help(state: &Snapshot) -> Vec<String> {
    let mut lines: Vec<_> = AUDIO_SHORTCUTS.iter()
        .filter(|(_, command, _)| command.available(state))
        .filter_map(|(binding, _, name)| binding.label().map(|label| format!("{label} – {name}")))
        .collect();
    lines.push("NVDA+End – stan i czas, a gdy są dostępne, także długość i przepływność.".to_owned());
    if Transport::SeekPercent(0).available(state) {
        lines.push("Cyfry od 0 do 9 – skocz do 0, 10, 20 procent i dalej do 90 procent.".to_owned());
    }
    if matches!(state.status, PlaybackStatus::Ready | PlaybackStatus::Stopped | PlaybackStatus::Ended | PlaybackStatus::Failed)
        || state.can_pause {
        lines.insert(0, "Spacja – odtwórz, wstrzymaj lub wznów.".to_owned());
    }
    if matches!(state.status, PlaybackStatus::Playing | PlaybackStatus::Paused) {
        lines.push("Shift+F3 – wróć na listę i zostaw bieżące audio w tle.".to_owned());
        if !state.can_seek {
            lines.push("Przewijanie jest niedostępne dla tego źródła.".to_owned());
        }
        if state.rate.is_none() {
            lines.push("Zmiana prędkości jest niedostępna dla tego źródła.".to_owned());
        }
    } else {
        lines.push("Uruchom odtwarzanie, aby sprawdzić dostępne skróty przewijania i prędkości.".to_owned());
    }
    if let Some(label) = ANNOUNCEMENTS_CHORD.label() {
        lines.push(format!("{label} – włącz lub wyłącz komunikaty odtwarzacza."));
    }
    lines.push("NVDA+End – odczytaj pasek stanu. Najpierw dostępny bitrate, potem czas i stan odtwarzania.".to_owned());
    lines.push("Escape – zamknij pomoc i wróć do odtwarzacza.".to_owned());
    lines
}

pub(super) fn rate_label(rate: u16) -> String {
    let detail = match rate.cmp(&100) {
        std::cmp::Ordering::Less => "wolniej",
        std::cmp::Ordering::Equal => "normalna prędkość",
        std::cmp::Ordering::Greater => "szybciej",
    };
    format!("{},{:02}×, {detail}", rate / 100, rate % 100)
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum PlaybackStatus {
    Ready,
    Loading,
    Playing,
    Paused,
    Stopped,
    Ended,
    Failed,
}

impl PlaybackStatus {
    fn label(self) -> &'static str {
        match self {
            Self::Ready => "Gotowe do odtwarzania",
            Self::Loading => "Przygotowywanie odtwarzania",
            Self::Playing => "Odtwarzanie",
            Self::Paused => "Wstrzymano",
            Self::Stopped => "Zatrzymano",
            Self::Ended => "Koniec nagrania",
            Self::Failed => "Nie udało się odtworzyć pliku",
        }
    }
}

#[derive(Clone)]
pub(super) enum ControlFeedback {
    Action(String),
    Error(&'static str),
}

impl ControlFeedback {
    pub(super) fn spoken(&self, announce_audio: bool) -> Option<&str> {
        match self {
            Self::Action(message) if announce_audio => Some(message),
            Self::Action(_) => None,
            Self::Error(message) => Some(message),
        }
    }
}

#[derive(Clone)]
pub(super) struct Snapshot {
    pub status: PlaybackStatus,
    pub position: Option<u64>,
    pub duration: Option<u64>,
    pub bitrate: Option<u32>,
    pub can_pause: bool,
    pub can_seek: bool,
    pub rate: Option<u16>,
    pub control_feedback: Option<ControlFeedback>,
    failure: Option<String>,
}

impl Snapshot {
    pub fn new(status: PlaybackStatus) -> Self {
        Self {
            status,
            position: None,
            duration: None,
            bitrate: None,
            can_pause: false,
            can_seek: false,
            rate: None,
            control_feedback: None,
            failure: None,
        }
    }

    pub fn failed(reason: &str) -> Self {
        Self { failure: Some(error_text::for_display(reason)), ..Self::new(PlaybackStatus::Failed) }
    }

    fn status_text(&self) -> String {
        match &self.failure {
            Some(reason) => format!("{}. {reason}", self.status.label()),
            None => self.status.label().to_owned(),
        }
    }

    pub(super) fn time_report(&self, action: Transport, detailed: bool) -> Option<String> {
        let (label, seconds) = match action {
            Transport::TimeElapsed => ("Upłynęło", self.position?),
            Transport::TimeRemaining => ("Pozostało", self.duration?.saturating_sub(self.position?)),
            Transport::TimeTotal => ("Całkowity czas", self.duration?),
            _ => return None,
        };
        Some(if detailed { format!("{label} {}", time(seconds)) } else { time(seconds) })
    }

    pub(super) fn transport_feedback(&self, action: Transport, succeeded: bool) -> Option<ControlFeedback> {
        if !succeeded {
            return Some(ControlFeedback::Error("Ta czynność nie jest dostępna dla bieżącego odtwarzania."));
        }
        let label = match action {
            Transport::SeekPercent(percent) => format!("{percent} procent"),
            Transport::Seek(_) | Transport::SeekBeforeEnd(_) => format!("Pozycja {}", time(self.position?)),
            Transport::SeekMillis(millis) => format!("Pozycja {}", audio_clip::clock(millis)),
            Transport::ChangeRate(_) | Transport::ResetRate => rate_label(self.rate?),
            _ => return None,
        };
        Some(ControlFeedback::Action(label))
    }

    fn time_label(&self) -> Option<String> {
        match (self.position, self.duration) {
            (Some(p), Some(d)) => Some(format!("{} z {}", time(p), time(d))),
            (Some(p), None) => Some(time(p)),
            (None, Some(d)) => Some(format!("Czas trwania {}", time(d))),
            _ => None,
        }
    }

    fn text(&self) -> String {
        let mut parts = vec![self.status_text()];
        parts.extend(self.time_label());
        parts.extend(self.bitrate.map(|n| format!("{n} kb/s")));
        parts.extend(self.rate.map(rate_label));
        parts.join(", ")
    }

    fn bar_text(&self) -> String {
        let mut parts = Vec::new();
        parts.extend(self.bitrate.filter(|n| *n > 0).map(|n| format!("{n} kbps")));
        parts.extend(self.time_label());
        parts.push(self.status_text());
        parts.extend(self.rate.map(rate_label));
        parts.join(", ")
    }
}

pub(super) fn time(seconds: u64) -> String {
    let hours = seconds / 3600;
    let minutes = (seconds / 60) % 60;
    let seconds = seconds % 60;
    if hours > 0 {
        format!("{hours}:{minutes:02}:{seconds:02}")
    } else {
        format!("{minutes}:{seconds:02}")
    }
}

pub(super) type Feedback = Arc<Mutex<Snapshot>>;

#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub(super) struct SavedPosition {
    path: PathBuf,
    bytes: u64,
    modified: SystemTime,
    #[serde(default)]
    offset: Option<u64>,
    #[serde(default, skip_serializing_if="Option::is_none")]
    context:Option<(String,String,i32)>,
    seconds: u64,
}

impl SavedPosition {
    fn for_path(path: PathBuf) -> Option<Self> {
        let metadata = fs::metadata(&path).ok()?;
        Some(Self { path, bytes: metadata.len(), modified: metadata.modified().ok()?, offset: None, context:None,seconds: 0 })
    }

    fn same_file(&self, other: &Self) -> bool {
        self.path == other.path && self.bytes == other.bytes && self.modified == other.modified
    }
}

pub(super) struct AudioSession {
    id: u64,
    source: MediaPreviewSource,
    sender: Sender<MediaPreviewCommand>,
    cancel: Arc<AtomicBool>,
    snapshot: Feedback,
    resume_at: Option<u64>,
    keep_playing: bool,
    position_at_stop: Option<u64>,
    clip: Option<audio_clip::Selection>,
    clip_folder: Option<PathBuf>,
    edited: bool,
}

impl AudioSession {
    fn tag_path(&self)->Option<&Path>{
        if let MediaPreviewSource::Local{path,..}=&self.source
          && self.clip.is_some() && audio_tags::supported(path) { Some(path.as_path()) } else {None}
    }

    fn new(id: u64, source: MediaPreviewSource, sender: Sender<MediaPreviewCommand>, resume_at: Option<u64>,
        clips_supported: bool, clip_folder: Option<PathBuf>) -> Self
    {
        let clip = clips_supported.then(|| {
            let mut selection = audio_clip::Selection::default();
            if let MediaPreviewSource::Local { path, .. } = &source {
                selection.edit_version = audio_conversion::cut::source_version(path);
            }
            selection
        });
        Self {
            id,
            source,
            sender,
            cancel: Arc::new(AtomicBool::new(false)),
            snapshot: Arc::new(Mutex::new(Snapshot::new(PlaybackStatus::Ready))),
            resume_at,
            keep_playing: false,
            position_at_stop: None,
            clip,
            edited: false,
            clip_folder,
        }
    }

    fn snapshot(&self) -> Snapshot {
        self.snapshot
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner)
            .clone()
    }

    fn snapshot_for_display(&self) -> Snapshot {
        let mut stored = self.snapshot.lock().unwrap_or_else(std::sync::PoisonError::into_inner);
        let mut snapshot = stored.clone();
        snapshot.control_feedback = stored.control_feedback.take();
        snapshot
    }

    fn play_or_pause(&mut self) {
        let state = self.snapshot();
        match state.status {
            PlaybackStatus::Ready
            | PlaybackStatus::Stopped
            | PlaybackStatus::Ended
            | PlaybackStatus::Failed => {
                self.cancel = Arc::new(AtomicBool::new(false));
                self.position_at_stop = None;
                self.snapshot = Arc::new(Mutex::new(Snapshot::new(PlaybackStatus::Loading)));
                if self
                    .sender
                    .send(MediaPreviewCommand::Play {
                        id: self.id,
                        source: self.source.clone(),
                        cancel_flag: self.cancel.clone(),
                        feedback: Some(self.snapshot.clone()),
                        resume_at: self.resume_at.take(),
                        cached_file: self.clip.as_ref().and_then(audio_clip::Selection::file).filter(|file| file.temporary),
                    })
                    .is_err()
                {
                    *self
                        .snapshot
                        .lock()
                        .unwrap_or_else(std::sync::PoisonError::into_inner) =
                        Snapshot::new(PlaybackStatus::Failed);
                }
            }
            PlaybackStatus::Playing | PlaybackStatus::Paused if state.can_pause => {
                self.control(Transport::PauseOrResume)
            }
            _ => {}
        }
    }

    fn control(&self, transport: Transport) {
        let _ = self.sender.send(MediaPreviewCommand::Transport {
            id: self.id,
            transport,
        });
    }

    fn can_prepare_clip(&self) -> bool {
        self.clip.is_some() && matches!(self.source, MediaPreviewSource::Remote { stream_url: Some(_), .. })
    }

    fn available_clip_commands(&self, can_seek: bool) -> impl Iterator<Item = ClipCommand> + '_ {
        let can_prepare = self.can_prepare_clip();
        self.clip.iter().flat_map(move |clip| {
            ClipCommand::ALL.into_iter().filter(move |command| {
                command.unavailable(clip, can_seek, can_prepare).is_none()
            })
        })
    }

    fn clip_command(&mut self, command: ClipCommand, window: HWND, nvda: &NvdaController) -> Option<ClipCommand> {
        let state = self.snapshot();
        let can_prepare = self.can_prepare_clip();
        let Some(clip) = self.clip.as_mut() else { return None; };
        if let Some(reason) = command.unavailable(clip, state.can_seek, can_prepare) {
            nvda.speak(reason);
            return None;
        }
        match command {
            ClipCommand::Prepare => {
                if let MediaPreviewSource::Remote { stream_url, .. } = &mut self.source {
                    *stream_url = None;
                    self.stop();
                    self.resume_at = state.position;
                    self.play_or_pause();
                }
            }
            ClipCommand::Mark(point) => {
                if self.sender.send(MediaPreviewCommand::ClipPosition {
                    id: self.id, point, window: window as usize, file: clip.file_slot(),
                }).is_err() {
                    nvda.speak("Nie udało się odczytać pozycji odtwarzania.");
                }
            }
            ClipCommand::Jump(point) => {
                if let Some(millis) = clip.position(point) {
                    self.control(Transport::SeekMillis(millis));
                }
            }
            ClipCommand::Save | ClipCommand::Cut => return Some(command),
            ClipCommand::Clear => {
                clip.clear();
                nvda.speak("Wyczyszczono granice fragmentu.");
            }
        }
        None
    }

    unsafe fn cut(&mut self, owner: HWND, nvda: &NvdaController) -> io::Result<()> {
        use audio_conversion::cut::{self, ResultFile};
        let export = self.clip_export()?;
        let path = export.original;
        let range = export.range;
        let Some(expected) = self.clip.as_ref().and_then(|c| c.edit_version.clone()) else { return Ok(()); };
        if export.input.temporary || export.input.path != path || !matches!(self.source, MediaPreviewSource::Local { .. }) {
            return Err(io::Error::other("Wybierz nagranie w folderze Windows."));
        }
        let summary = format!("{} od {} do {}. Długość fragmentu {}.", display_name(&path),
            audio_clip::clock(range.start), audio_clip::clock(range.end), audio_clip::clock(range.length()));
        if show_choice_prompt(owner, "Wytnij fragment z nagrania", vec![summary.clone(),
            "Nagranie zostanie skrócone. Oryginał pozostanie obok z dopiskiem „przed edycją”.".into(),
            "Dźwięk będzie ponownie kodowany. Jeśli plik jest zablokowany, powstanie kopia „po edycji”.".into()],
            vec![DialogButton { id: ID_DIALOG_NO, label: "&Nie, pozostaw plik", is_default: true },
                 DialogButton { id: ID_DIALOG_YES, label: "&Tak, wytnij fragment", is_default: false }],
            Some(nvda)) != ID_DIALOG_YES { return Ok(()); }

        let before = self.snapshot();
        self.stop();
        let rewritten = Arc::new(AtomicBool::new(false));
        let flag = Arc::clone(&rewritten);
        let source = path.clone();
        let outcome = run_progress_dialog(owner, "Wycinanie fragmentu audio", vec![summary.clone()], Some(nvda),
            ProgressDialogOptions::file_transfer(), move |window, sender, canceled, _| {
                let mut last = 0;
                let result = cut::remove(&source, &expected, range, &canceled, |percent| {
                    if percent > last {
                        last = percent;
                        let _ = sender.send(ProgressEvent::Measured(
                            vec![summary.clone(), format!("Postęp: {percent} procent")], Some(percent)));
                        PostMessageW(window, WM_PROGRESS_EVENT, 0, 0);
                    }
                });
                let (outcome, speech) = match result {
                    Ok(ResultFile::Edited(backup)) => {
                        flag.store(true, Ordering::Release);
                        (WorkerOutcome::Success, format!("Wycięto fragment. Oryginał w pliku {}.", display_name(&backup)))
                    }
                    Ok(ResultFile::Copy(copy)) => (WorkerOutcome::Success,
                        format!("Oryginał bez zmian. Zapisano kopię {}.", display_name(&copy))),
                    Err(e) if e.kind() == io::ErrorKind::Interrupted =>
                        (WorkerOutcome::Canceled, "Anulowano wycinanie.".into()),
                    Err(e) => {
                        let text = format!("Nie udało się wyciąć fragmentu. {e}");
                        (WorkerOutcome::Error(text.clone()), text)
                    }
                };
                let _ = sender.send(ProgressEvent::Finished { lines: vec![speech.clone()], speech, outcome });
                PostMessageW(window, WM_PROGRESS_EVENT, 0, 0);
            });
        self.edited |= matches!(outcome, Ok(WorkerOutcome::Success));
        let changed = rewritten.load(Ordering::Acquire);
        if changed && let Some(clip) = self.clip.as_mut() {
            clip.clear();
            clip.edit_version = cut::source_version(&path);
        }
        let resume_ms = if before.duration.is_some_and(|s| range.end + 500 >= s * 1000) {
            range.start.saturating_sub(1000)
        } else { range.start };
        self.resume_at = if changed { Some(resume_ms / 1000) } else { before.position };
        self.position_at_stop = self.resume_at;
        if before.status == PlaybackStatus::Playing {
            self.play_or_pause();
            if changed { self.control(Transport::SeekMillis(resume_ms)); }
        }
        outcome.map(|_| ())
    }

    fn clip_export(&self) -> io::Result<audio_clip::Export> {
        let clip = self.clip.as_ref().ok_or_else(|| io::Error::other("To nagranie nie ma dostępnych poleceń fragmentu."))?;
        Ok(audio_clip::Export {
            range: clip.range().map_err(io::Error::other)?,
            input: clip.file().ok_or_else(|| io::Error::other("Odtwórz nagranie i ustaw granice fragmentu."))?,
            original: self.source.path().to_path_buf(),
            initial_folder: self.clip_folder.clone(),
        })
    }

    fn stop(&mut self) {
        self.position_at_stop = self.snapshot().position;
        self.cancel.store(true, Ordering::Release);
        self.control(Transport::Stop);
        self.snapshot = Arc::new(Mutex::new(Snapshot::new(PlaybackStatus::Stopped)));
    }
}

impl Drop for AudioSession {
    fn drop(&mut self) {
        if !self.keep_playing {
            self.cancel.store(true, Ordering::Release);
            self.control(Transport::Stop);
        }
    }
}

pub(super) fn set_feedback(feedback: Option<&Feedback>, next: Snapshot) {
    if let Some(feedback) = feedback {
        *feedback
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner) = next;
    }
}

pub(super) fn refresh_feedback(feedback: &Feedback, mut next: Snapshot) {
    let mut previous = feedback.lock().unwrap_or_else(std::sync::PoisonError::into_inner);
    next.control_feedback = previous.control_feedback.take();
    *previous = next;
}

pub(super) fn is_text(path: &Path) -> bool {
    path.extension().and_then(OsStr::to_str).is_some_and(|ext| {
        matches!(
            ext.to_ascii_lowercase().as_str(),
            "txt"
                | "md"
                | "markdown"
                | "html"
                | "htm"
                | "xhtml"
                | "log"
                | "csv"
                | "tsv"
                | "ini"
                | "json"
                | "xml"
                | "yaml"
                | "yml"
                | "toml"
        )
    })
}

struct PrefixWriter {
    buffer: Arc<Mutex<Vec<u8>>>,
    canceled: Arc<AtomicBool>,
    limit: usize,
}

impl Write for PrefixWriter {
    fn write(&mut self, data: &[u8]) -> io::Result<usize> {
        if self.canceled.load(Ordering::Relaxed) {
            return Err(io::Error::other("Anulowano podgląd tekstu"));
        }
        let mut buffer = self
            .buffer
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        let remaining = self.limit + 1 - buffer.len();
        if remaining == 0 && !data.is_empty() {
            return Err(io::Error::other("Odczytano początek pliku"));
        }
        let count = data.len().min(remaining);
        buffer.extend_from_slice(&data[..count]);
        Ok(count)
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn read_file_prefix(
    path: &Path,
    remote: Option<&RemoteLocation>,
    canceled: &Arc<AtomicBool>,
    limit: usize,
) -> io::Result<Vec<u8>> {
    if canceled.load(Ordering::Relaxed) {
        return Err(io::Error::other("Anulowano podgląd tekstu"));
    }
    let Some(remote) = remote else {
        return read_prefix(fs::File::open(path)?, limit);
    };
    if remote.uses_sftp_sudo() {
        let source = shell_quote_posix(&remote_shell_path(path));
        let output = exec_sftp_sudo_command(
            &remote.resource,
            &format!(
                "{{ [ -f {source} ] && head -c {} -- {source} && printf 'AMIGAFM_TEXT_END\\0'; }} | od -An -v -tx1",
                limit + 1,
            ),
        )?;
        return sftp_sudo_transfer::decode_complete_listing(&output, SUDO_TEXT_END)
            .ok_or_else(|| io::Error::other("Serwer nie potwierdził odczytu tekstu"));
    }

    let mut client = connect_remote_client(&remote.resource)?;
    if let RemoteClient::Http(http) | RemoteClient::WebDav(_, http) = &client {
        let url = http.url_for_path(path, false)?;
        return read_prefix(http.request(Method::GET, url)?, limit);
    }

    let buffer = Arc::new(Mutex::new(Vec::new()));
    let result = client.download_to(
        path,
        Box::new(PrefixWriter {
            buffer: Arc::clone(&buffer),
            canceled: Arc::clone(canceled),
            limit,
        }),
    );
    client.disconnect();

    let mut buffer = buffer
        .lock()
        .unwrap_or_else(std::sync::PoisonError::into_inner);
    // The extra byte proves this is a prefix even when the writer stopped the transfer.
    if buffer.len() <= limit {
        result?;
    }
    Ok(std::mem::take(&mut *buffer))
}

pub(super) fn read_prefix(reader: impl Read, limit: usize) -> io::Result<Vec<u8>> {
    let mut buffer = Vec::new();
    reader.take((limit + 1) as u64).read_to_end(&mut buffer)?;
    Ok(buffer)
}

fn format_text_preview(mut buffer: Vec<u8>, markup: bool) -> String {
    let shortened = buffer.len() > TEXT_LIMIT;
    if shortened {
        buffer.truncate(TEXT_LIMIT);
    }
    let decoded = decode(&buffer, markup, shortened);
    let mut result = decoded.warning.map(|warning| format!("Uwaga: {warning}\n\n")).unwrap_or_default();
    if shortened {
        result.push_str("Uwaga: plik jest za długi na podgląd. Pokazano pierwsze 256 KB. Całość otwiera Enter w panelu.\n\n");
    }
    result.push_str(&decoded.text);
    if shortened {
        result.push_str("\n\nPokazano początek pliku.");
    }
    result.replace("\r\n", "\n").replace('\r', "\n").replace('\n', "\r\n")
}


enum Contents {
    Text(String),
    Audio(AudioSession),
}

pub(super) fn clip_position_message(point: ClipPoint) -> u32 {
    match point {
        ClipPoint::Start => CLIP_START_POSITION,
        ClipPoint::End => CLIP_END_POSITION,
    }
}

struct View<'a> {
    contents: Contents,
    nvda: &'a NvdaController,
    bindings: &'a shortcut_bindings::Bindings,
    conversion: Option<&'a shortcut_bindings::Bindings>,
    convert: bool,
    announce_audio: bool,
    detailed: bool,
    controls: Vec<HWND>,
    status: HWND,
    play: HWND,
    stop: HWND,
    back: HWND,
    forward: HWND,
    announcements_check: HWND,
    text_field: HWND,
    previous_text: String,
    previous_status: PlaybackStatus,
    restore_play_focus: bool,
    clip_menu: bool,
    edit_tags: bool,
    clip_help: bool,
    pending_clip: Option<ClipCommand>,
    ended: bool,
}

pub(super) unsafe fn register() -> Result<(), String> {
    register_class(CLASS, Some(window_proc))
}

fn is_document_preview(path: &Path) -> bool {
    is_text(path) || Format::for_path(path).is_some()
}

pub(super) fn supports_result_preview(path: &Path) -> bool {
    is_document_preview(path) || is_media_extension(path)
}

pub(super) fn document_preview_missing_engine(path: &Path) -> Option<&'static str> {
    match Format::for_path(path)? {
        Format::LegacyWord if super::legacy_word_preview::Engine::discover().is_none() => {
            Some(super::legacy_word_preview::ENGINE_REQUIRED)
        }
        format if format.pandoc_reader().is_some() && super::markdown_export::Engine::discover().is_none() => {
            Some(super::markdown_export::PREVIEW_ENGINE_REQUIRED)
        }
        _ => None,
    }
}

impl AppState {
    pub(super) fn file_preview_unavailable(&self, panel_index: usize) -> Option<&'static str> {
        const UNAVAILABLE: &str = "Wybierz obsługiwany dokument, tekst lub plik multimedialny";
        let panel = &self.panels[panel_index];
        let Some(entry) = panel.selected_entry().filter(|entry| entry.kind == EntryKind::File) else {
            return Some(UNAVAILABLE);
        };
        if let Some(path) = entry.link_target.as_deref().or(entry.path.as_deref()).filter(|path| is_document_preview(path)) {
            return document_preview_missing_engine(path);
        }
        (self.media_preview.is_none() || Self::media_preview_source(&panel.location, entry).is_err()).then_some(UNAVAILABLE)
    }

    pub(super) unsafe fn show_file_preview(&mut self, panel_index: usize) {
        let Some(entry) = self.panels[panel_index].selected_entry().cloned() else {
            return;
        };
        let location = self.panels[panel_index].location.clone();
        self.show_preview_for_entry(panel_index, &location, &entry, true);
    }

    pub(super) unsafe fn show_result_file_preview(&mut self, panel_index: usize, path: PathBuf) {
        let Some(folder) = path.parent() else { return; };
        let location = PanelLocation::Filesystem(folder.to_path_buf());
        let name = display_name(&path);
        let result = run_read_only_worker(
            self.hwnd, "Sprawdzanie dostępności pliku", vec![name.clone()], &self.nvda,
            move |canceled| -> io::Result<PanelEntry> {
                check_summary_canceled(canceled)?;
                let entry = PanelEntry::from_path(path)?;
                if entry.kind == EntryKind::File {
                    Ok(entry)
                } else {
                    Err(io::Error::other("Pozycja nie jest już plikiem. Odśwież wyniki."))
                }
            },
        );
        match result {
            Ok(Some(Ok(entry))) => self.show_preview_for_entry(panel_index, &location, &entry, false),
            Ok(None) => {}
            Ok(Some(Err(error))) | Err(error) => {
                self.report_error(format!("Nie można otworzyć podglądu pliku „{name}”. {error}"));
            }
        }
    }

    unsafe fn show_preview_for_entry(
        &mut self, panel_index: usize, location: &PanelLocation, entry: &PanelEntry, select_output: bool,
    ) {
        if matches!(location, PanelLocation::Archive(_)) && !self.unlock_panel_items(panel_index, entry.path.as_slice()) {
            return;
        }
        let path = entry.link_target.as_deref().or(entry.path.as_deref());
        if let Some((path, format)) = path.and_then(|path| Format::for_path(path).map(|format| (path, format)))
            && format != Format::PlainText
        {
            self.show_structured_document(panel_index, location, entry, path.to_path_buf(), format, select_output);
            return;
        }
        let mut text_key = path.filter(|p| is_text(p)).and_then(|p| self.text_key(location, p));
        let mut caret = self.text_offset(&text_key);
        let detailed = self.view_options.announce_extra_actions;
        let mut position_key = None;
        let mut conversion_path = None;
        let contents = if let Some(path) = path.filter(|path| is_text(path)) {
            let path = path.to_path_buf();
            let archive_path = match location {
                PanelLocation::Archive(archive) => Some(archive.archive_path.clone()),
                _ => None,
            };
            let remote = match location {
                PanelLocation::Remote(remote) => Some(remote.clone()),
                _ => None,
            };
            if Self::can_convert_preview(location, &path) {
                conversion_path = Some(path.clone());
            }
            let size = entry.size_bytes;
            let markup = path.extension().is_some_and(|extension| extension.eq_ignore_ascii_case("xml"));
            let result = run_read_only_worker(
                self.hwnd,
                "Wczytywanie tekstu do podglądu",
                vec![entry.name.clone()],
                &self.nvda,
                move |canceled| {
                    match archive_path {
                        Some(archive) => read_7z_item_prefix(&archive, &path, size, TEXT_LIMIT, canceled),
                        None => read_file_prefix(&path, remote.as_ref(), canceled, TEXT_LIMIT),
                    }.map(|bytes| format_text_preview(bytes, markup))
                },
            );
            match result {
                Ok(Some(Ok(text))) => Contents::Text(text),
                Ok(None) => return,
                Ok(Some(Err(error))) | Err(error) => {
                    self.report_error(format!("Nie można wyświetlić tekstu. {error}"));
                    return;
                }
            }
        } else {
            let source = match Self::media_preview_source(location, entry) {
                Ok(source) => source,
                Err(error) => {
                    self.notify(error);
                    return;
                }
            };
            let path = source.path();
            if audio_conversion::supports_input(path) && Self::can_convert_preview(location, path) {
                conversion_path = Some(path.to_path_buf());
            }
            let can_save_clip = conversion_path.is_some() && match &source {
                MediaPreviewSource::Remote { stream_url: Some(_), .. } => entry.size_bytes.is_some_and(|size| size > 0),
                _ => true,
            };
            let clip_folder = if can_save_clip {
                match &source {
                    MediaPreviewSource::Local { path, .. } => path.parent().map(Path::to_path_buf),
                    _ => self.panels[1 - panel_index].current_dir_owned().or_else(|| {
                        panel_navigation::windows_folder(&windows::Win32::UI::Shell::FOLDERID_Downloads).ok()
                    }),
                }
            } else {
                None
            };
            let Some(controller) = &mut self.media_preview else {
                return;
            };
            controller.stop();
            let id = controller.next_id;
            controller.next_id = id.wrapping_add(1).max(1);
            if self.view_options.audio_resume && let MediaPreviewSource::Local { path, .. } = &source {
                position_key = SavedPosition::for_path(path.clone());
            }
            let resume_at = position_key.as_ref().and_then(|current| {
                self.settings.audio_positions.iter().find(|saved| current.same_file(saved)).map(|saved| saved.seconds)
            });
            Contents::Audio(AudioSession::new(id, source, controller.sender.clone(), resume_at, can_save_clip, clip_folder))
        };
        let owner = self.hwnd;
        let nvda = self.nvda.clone();
        let bindings = self.settings.keyboard_shortcuts.clone();
        // Standard Win32 EDIT uses two UTF-16 units for CRLF.
        let context=if let (Some(key),Contents::Text(text))=(&text_key,&contents) && text.len()<=8*1024*1024{
            let index=ContextIndex::new(text);
            if let Some(saved)=self.settings.audio_positions.iter().find(|saved|saved.path==key.path && saved.offset.is_some())
                && !key.same_file(saved) && let Some(ctx)=&saved.context
                && let Some(found)=index.locate(ctx,saved.offset.unwrap_or_default() as i32){
                caret=found as u64;
            }
            Some(index)
        }else{None};
        let autoplay = self.view_options.audio_autoplay;
        let announce_audio = self.view_options.audio_announcements;
        let mut convert = |preview| {
            if let Some(path) = &conversion_path {
                self.convert_preview_file(preview, panel_index, location, path.clone(), entry.size_bytes, None, select_output);
            }
        };
        let conversion = conversion_path.is_some().then_some(&mut convert as &mut dyn FnMut(HWND));
        let (audio, announce_audio) = match show(owner, &entry.name, contents, &nvda,
            autoplay, announce_audio, detailed, &mut caret, &bindings, conversion) {
            Ok(result) => result,
            Err(error) => {
                self.report_error(error);
                return;
            }
        };
        let audio_was_text = audio.is_none();
        let mut settings_changed = announce_audio != self.view_options.audio_announcements;
        self.view_options.audio_announcements = announce_audio;
        if let Some(audio) = audio {
            let state = audio.snapshot();
            if audio.keep_playing && let Some(controller) = self.media_preview.as_mut() {
                controller.current_id = Some(audio.id);
                controller.current_feedback = Some(audio.snapshot.clone());
                controller.current_cancel = Some(audio.cancel.clone());
                controller.current_signature = Some(audio.source.signature());
                controller.enabled = true;
                controller.active = true;
                controller.follow_selection = false;
            }
            if audio.edited {
                let path = audio.source.path();
                let _ = self.refresh_panel_after_mutation(panel_index, Some(path.to_path_buf()));
                if position_key.is_some() { position_key = SavedPosition::for_path(path.to_path_buf()); }
            }
            if let Some(mut item) = position_key
                && (matches!(state.status, PlaybackStatus::Stopped | PlaybackStatus::Ended) || state.can_seek)
            {
                self.settings.audio_positions.retain(|saved| saved.path != item.path);
                if let Some(seconds) = state.position.or(audio.position_at_stop).filter(|&seconds| seconds > 0) {
                    item.seconds = seconds;
                    self.settings.audio_positions.insert(0, item);
                }
                self.settings.audio_positions.truncate(128);
                settings_changed = true;
            }
        }
        if audio_was_text {
            if let (Some(key),Some(index))=(&mut text_key,context){key.context=index.capture(caret as i32);}
            self.store_text_offset(text_key, caret);
        }
        if settings_changed {
            self.save_settings_or_report();
        }
    }

    fn text_key(&self, location: &PanelLocation, path: &Path) -> Option<SavedPosition> {
        if !self.view_options.text_resume || matches!(location, PanelLocation::Remote(_) | PanelLocation::Archive(_)) {
            return None;
        }
        SavedPosition::for_path(path.to_owned())
    }

    fn text_offset(&self, key: &Option<SavedPosition>) -> u64 {
        key.as_ref().and_then(|current| self.settings.audio_positions.iter()
            .find(|saved| current.same_file(saved))).and_then(|saved| saved.offset).unwrap_or_default()
    }

    unsafe fn store_text_offset(&mut self, key: Option<SavedPosition>, offset: u64) {
        if let Some(mut item) = key {
            self.settings.audio_positions.retain(|saved| saved.path != item.path);
            if offset > 0 {
                item.offset = Some(offset);
                self.settings.audio_positions.insert(0, item);
                self.settings.audio_positions.truncate(128);
            }
            self.save_settings_or_report();
        }
    }

    unsafe fn show_structured_document(
        &mut self, panel_index: usize, location: &PanelLocation, entry: &PanelEntry, path: PathBuf,
        format: Format, select_output: bool,
    ) {
        let archive = match location {
            PanelLocation::Archive(archive) => Some(archive.archive_path.clone()),
            _ => None,
        };
        let remote = match location {
            PanelLocation::Remote(remote) => Some(remote.clone()),
            _ => None,
        };
        let conversion_path = Self::can_convert_preview(location, &path).then(|| path.clone());
        let size = entry.size_bytes;
        let title = entry.name.clone();
        let key = if format == Format::Pdf { None } else { self.text_key(location, &path) };
        let mut offset = self.text_offset(&key);
        let result = if format == Format::Pdf && archive.is_none() && remote.is_none() {
            Ok(Some(document_preview::from_pdf(path, false)))
        } else {
            run_read_only_worker(
                self.hwnd,
                "Wczytywanie dokumentu do podglądu",
                vec![title.clone()],
                &self.nvda,
                move |canceled| {
                    if format == Format::Pdf {
                        let copy = match (archive.as_deref(), remote.as_ref()) {
                            (Some(archive), _) => {
                                let copy = unique_temp_file_path("AmigaFmPreview", "dokument-z-archiwum.pdf")?;
                                extract_archive_copy(archive, &path, size, &copy, canceled)?;
                                copy
                            }
                            (_, Some(remote)) => {
                                download_remote_file_to_temp_for_preview(remote, &path, canceled.clone())?
                            }
                            _ => return document_preview::from_pdf(path, false),
                        };
                        return document_preview::from_pdf(copy, true);
                    }
                    let packaged = matches!(format, Format::Word | Format::Epub);
                    let parse = |file: fs::File| match format {
                        Format::Epub => document_preview::from_epub(file, &title, canceled),
                        _ => document_preview::from_docx(file, &title, canceled),
                    };
                    if packaged && archive.is_none() && remote.is_none() {
                        if canceled.load(Ordering::Relaxed) {
                            return Err(io::Error::other("Anulowano podgląd dokumentu."));
                        }
                        return parse(fs::File::open(&path)?);
                    }
                    let reader = format.pandoc_reader();
                    let engine = reader.map(|_| super::markdown_export::Engine::discover()
                        .ok_or_else(|| io::Error::other(super::markdown_export::PREVIEW_ENGINE_REQUIRED))).transpose()?;
                    let legacy_word = (format == Format::LegacyWord).then(|| super::legacy_word_preview::Engine::discover()
                        .ok_or_else(|| io::Error::other(super::legacy_word_preview::ENGINE_REQUIRED))).transpose()?;
                    let bounded_document = packaged || reader.is_some() || legacy_word.is_some();
                    let limit = if bounded_document { document_preview::REMOTE_DOCX_LIMIT } else { TEXT_LIMIT };
                    let mut bytes = match &archive {
                        Some(archive) => read_7z_item_prefix(archive, &path, size, limit, canceled),
                        None => read_file_prefix(&path, remote.as_ref(), canceled, limit),
                    }?;
                    let shortened = bytes.len() > limit;
                    if shortened && bounded_document {
                        return Err(io::Error::other("Plik przekracza limit podglądu dokumentu."));
                    }
                    if let Some(engine) = legacy_word {
                        engine.preview(&bytes, &title, canceled)
                    } else if let Some((reader, engine)) = reader.zip(engine) {
                        engine.preview(&bytes, &title, reader, canceled)
                    } else if packaged {
                        if format == Format::Epub {
                            document_preview::from_epub(io::Cursor::new(bytes), &title, canceled)
                        } else {
                            document_preview::from_docx(io::Cursor::new(bytes), &title, canceled)
                        }
                    } else {
                        bytes.truncate(limit);
                        document_preview::from_text(format, &title, decode(&bytes, format == Format::Html, shortened), shortened)
                    }
                },
            )
        };
        match result {
            Ok(Some(Ok(document))) => {
                let preview_copy = document.pdf.as_ref().filter(|pdf| pdf.file.temporary)
                    .map(|pdf| Arc::clone(&pdf.file));
                let owner = self.hwnd;
                let nvda = self.nvda.clone();
                let bindings = self.settings.keyboard_shortcuts.clone();
                let open_pdf_text = self.view_options.open_pdf_text_in_preview;
                let mut convert = |preview| {
                    if let Some(path) = &conversion_path {
                        self.convert_preview_file(preview, panel_index, location, path.clone(),
                            entry.size_bytes, preview_copy.clone(), select_output);
                    }
                };
                let conversion = conversion_path.is_some().then_some(&mut convert as &mut dyn FnMut(HWND));
                if let Err(error) = document_window::show(owner, &entry.name, document, &nvda,
                    &bindings, conversion, false, open_pdf_text, key.as_ref().map(|_| &mut offset))
                {
                    self.report_error(error);
                } else {
                    self.store_text_offset(key, offset);
                }
            }
            Ok(None) => {}
            Ok(Some(Err(error))) | Err(error) => self.report_error(format!("Nie można wyświetlić dokumentu. {error}")),
        }
    }
}

unsafe fn show(
    owner: HWND,
    name: &str,
    contents: Contents,
    nvda: &NvdaController,
    autoplay: bool,
    announce_audio: bool,
    detailed: bool,
    caret: &mut u64,
    bindings: &shortcut_bindings::Bindings,
    mut convert: Option<&mut dyn FnMut(HWND)>,
) -> Result<(Option<AudioSession>, bool), String> {
    let old_focus = GetFocus();
    let height = match &contents {
        Contents::Audio(audio) if audio.clip.is_some() => 282,
        Contents::Audio(_) => 282,
        Contents::Text(_) => 475,
    };
    let mut view = View {
        contents,
        nvda,
        bindings,
        conversion: convert.is_some().then_some(bindings),
        convert: false,
        announce_audio,
        detailed,
        controls: Vec::new(),
        status: null_mut(),
        play: null_mut(),
        stop: null_mut(),
        back: null_mut(),
        forward: null_mut(),
        announcements_check: null_mut(),
        text_field: null_mut(),
        previous_text: String::new(),
        previous_status: PlaybackStatus::Ready,
        restore_play_focus: false,
        clip_menu: false,
        edit_tags: false,
        clip_help: false,
        pending_clip: None,
        ended: false,
    };
    EnableWindow(owner, 0);
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT,
        wide(CLASS).as_ptr(),
        wide(&format!("Podgląd pliku — {name}")).as_ptr(),
        WS_CAPTION | WS_SYSMENU | WS_CLIPCHILDREN | WS_CLIPSIBLINGS,
        CW_USEDEFAULT,
        CW_USEDEFAULT,
        690,
        height,
        owner,
        null_mut(),
        GetModuleHandleW(null()),
        (&mut view as *mut View<'_>).cast(),
    );
    if hwnd.is_null() {
        EnableWindow(owner, 1);
        SetFocus(old_focus);
        return Err(last_error_message("Nie udało się otworzyć podglądu"));
    }
    ShowWindow(hwnd, SW_SHOW);
    if !view.text_field.is_null() && *caret > 0 {
        let offset = (*caret).min(GetWindowTextLengthW(view.text_field) as u64);
        SendMessageW(view.text_field, EM_SETSEL, offset as usize, offset as isize);
        SendMessageW(view.text_field, windows_sys::Win32::UI::Controls::EM_SCROLLCARET, 0, 0);
    }
    SetFocus(view.controls[0]);
    if autoplay && let Contents::Audio(audio) = &mut view.contents {
        audio.play_or_pause();
        update_audio(&mut view);
    }
    if matches!(view.contents, Contents::Text(_)) {
        nvda.speak_non_interrupting(&format!("{TEXT_FIELD_NAME}, tylko do odczytu."));
        // A remembered place skips the notes at the top.
        if *caret > 0 && let Contents::Text(text) = &view.contents {
            for note in text.lines().step_by(2).take_while(|line| line.starts_with("Uwaga: ")) {
                nvda.speak_non_interrupting(note);
            }
        }
    }
    let mut message: MSG = std::mem::zeroed();
    while !view.ended {
        if std::mem::take(&mut view.edit_tags) {
            let path=match &view.contents { Contents::Audio(audio)=>audio.tag_path().map(Path::to_owned), _=>None };
            if let Some(path)=path
                && audio_tags::edit(hwnd,path.clone()).is_some()
                && let Contents::Audio(audio)=&mut view.contents {
                audio.edited=true;
                if let Some(clip)=&mut audio.clip {clip.edit_version=audio_conversion::cut::source_version(&path);}
                nvda.speak("Zapisano tagi.");
            }
        }
        if std::mem::take(&mut view.convert) && let Some(convert) = convert.as_mut() {
            let focus = GetFocus();
            convert(hwnd);
            if IsChild(hwnd, focus) != 0 && IsWindowEnabled(focus) != 0 {
                SetFocus(focus);
            }
        }
        if std::mem::take(&mut view.clip_menu) {
            let focus = GetFocus();
            if let Some(command) = pick_clip_command(hwnd, &view.contents, nvda) && let Contents::Audio(audio) = &mut view.contents {
                view.pending_clip = audio.clip_command(command, hwnd, nvda);
            }
            SetFocus(focus);
        }
        if let Some(action) = view.pending_clip.take() {
            let focus = GetFocus();
            if let Contents::Audio(audio) = &mut view.contents {
                if action == ClipCommand::Cut {
                    if let Err(error) = audio.cut(hwnd, nvda) {
                        nvda.speak(&format!("Nie udało się wyciąć fragmentu. {error}"));
                    }
                } else if let Err(error) = audio.clip_export().and_then(|export| audio_clip::export(hwnd, export, nvda)) {
                    nvda.speak(&format!("Nie udało się zapisać fragmentu. {error}"));
                }
            }
            SetFocus(if IsWindowEnabled(focus) != 0 { focus } else { view.play });
        }
        match GetMessageW(&mut message, null_mut(), 0, 0) {
            -1 => break,
            0 => {
                PostQuitMessage(message.wParam as i32);
                break;
            }
            _ => {}
        }
        if matches!(message.message, WM_KEYDOWN | WM_SYSKEYDOWN)
            && (message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0)
        {
            let key = message.wParam as u16;
            let modifiers = panel_key_modifiers();
            if matches!(view.contents, Contents::Audio(_))
                && (!(modifiers.control && modifiers.alt) || left_alt_only())
                && bindings.action_for_key(key, modifiers) == Some(PanelAction::CommandPalette)
            {
                if message.lParam & (1 << 30) == 0 {
                    if view.clip_help {
                        view.nvda.speak("Otwórz paletę poleceń odtwarzacza.");
                    } else {
                        show_audio_palette(hwnd, &mut view);
                    }
                }
                continue;
            }
            if let Contents::Audio(audio) = &mut view.contents {
                if audio.tag_path().is_some() && KeyChord::new(key,modifiers)==TAG_CHORD && !tag_shortcut(bindings).is_empty() {
                    if message.lParam & (1 << 30)==0 {
                        if view.clip_help {view.nvda.speak(audio_tags::HELP);}else{view.edit_tags=true;}
                    }
                    continue;
                }
                if audio.clip.is_some()
                    && handle_clip_key(hwnd, &mut view.clip_help, &mut view.pending_clip,
                        audio, key, modifiers, message.lParam & (1 << 30) != 0, bindings, view.conversion, view.nvda)
                {
                    continue;
                }
                if KeyChord::new(key, modifiers) == ANNOUNCEMENTS_CHORD {
                    if message.lParam & (1 << 30) == 0 {
                        view.announce_audio = !view.announce_audio;
                        SendMessageW(view.announcements_check, BM_SETCHECK, usize::from(view.announce_audio), 0);
                        view.nvda.speak(if view.announce_audio { "Komunikaty odtwarzacza włączone." } else { "Komunikaty odtwarzacza wyłączone." });
                    }
                    continue;
                }
                if KeyChord::new(key, modifiers) == BACKGROUND_CHORD {
                    if matches!(audio.snapshot().status, PlaybackStatus::Playing | PlaybackStatus::Paused) {
                        audio.keep_playing = true;
                        break;
                    }
                    view.nvda.speak("Najpierw uruchom odtwarzanie.");
                    continue;
                }
                if KeyChord::new(key, modifiers) == PLAY_CHORD && GetFocus() != view.announcements_check {
                    if message.lParam & (1 << 30) == 0 {
                        if IsWindowEnabled(view.play) != 0 {
                            PostMessageW(hwnd, WM_COMMAND, usize::from(PLAY), 0);
                        } else if audio.snapshot().status == PlaybackStatus::Playing {
                            view.nvda.speak("Pauza jest niedostępna dla tego źródła.");
                        }
                    }
                    continue;
                }
                if KeyChord::new(key, modifiers) == HELP_CHORD {
                    if message.lParam & (1 << 30) == 0 {
                        show_audio_help(hwnd, audio, view.nvda, bindings, view.conversion);
                    }
                    continue;
                }
                if let Some(action) = audio_transport(key, modifiers, left_alt_only()) {
                    let state = audio.snapshot();
                    if let Some(report) = state.time_report(action, view.detailed) {
                        if message.lParam & (1 << 30) == 0 {
                            view.nvda.speak(&report);
                        }
                    } else if action.available(&state) {
                        audio.control(action);
                    } else if message.lParam & (1 << 30) == 0 {
                        let text = if !matches!(state.status, PlaybackStatus::Playing | PlaybackStatus::Paused) {
                            "Najpierw uruchom odtwarzanie."
                        } else if matches!(action, Transport::Seek(_) | Transport::SeekPercent(_) | Transport::SeekBeforeEnd(_)) {
                            "Przewijanie jest niedostępne dla tego źródła."
                        } else if matches!(action, Transport::TimeElapsed | Transport::TimeRemaining | Transport::TimeTotal) {
                            "Czas jest niedostępny dla tego źródła."
                        } else {
                            "Zmiana prędkości jest niedostępna dla tego źródła."
                        };
                        view.nvda.speak(text);
                    }
                    continue;
                }
            }
            if key == VK_F1 && modifiers == Modifiers::NONE {
                if message.lParam & (1 << 30) == 0 {
                    show_text_preview_help(hwnd, view.nvda, view.conversion);
                }
                continue;
            }
            if let Some(bindings) = view.conversion
                && (!(modifiers.control && modifiers.alt) || left_alt_only())
                && bindings.action_for_key(key, modifiers) == Some(PanelAction::ConvertDocument)
            {
                if message.lParam & (1 << 30) == 0 {
                    view.convert = true;
                }
                continue;
            }
            if message.message != WM_KEYDOWN {
                TranslateMessage(&message);
                DispatchMessageW(&message);
                continue;
            }
            match message.wParam as u16 {
                VK_ESCAPE => break,
                VK_TAB => {
                    view.restore_play_focus = false;
                    let enabled: Vec<_> = view
                        .controls
                        .iter()
                        .copied()
                        .filter(|&control| IsWindowEnabled(control) != 0)
                        .collect();
                    focus_in_order(&enabled, GetFocus(), shift_pressed());
                    continue;
                }
                VK_RETURN
                    if message.hwnd != view.text_field && view.controls.contains(&message.hwnd) =>
                {
                    if message.lParam & (1 << 30) == 0 {
                        SendMessageW(message.hwnd, BM_CLICK, 0, 0);
                    }
                    continue;
                }
                _ => {}
            }
        }
        TranslateMessage(&message);
        DispatchMessageW(&message);
    }
    if !view.text_field.is_null() {
        let mut start = 0u32;
        SendMessageW(view.text_field, windows_sys::Win32::UI::Controls::EM_GETSEL, (&mut start as *mut u32) as usize, 0);
        *caret = start.into();
    }
    KillTimer(hwnd, TIMER);
    EnableWindow(owner, 1);
    DestroyWindow(hwnd);
    let result = match view.contents {
        Contents::Audio(audio) => Some(audio),
        Contents::Text(_) => None,
    };
    if !old_focus.is_null() && IsWindow(old_focus) != 0 {
        SetFocus(old_focus);
    } else {
        SetFocus(owner);
    }
    Ok((result, view.announce_audio))
}

#[derive(Clone, Copy)]
enum AudioPaletteAction {
    Button(u16),
    Transport(Transport),
    Clip(ClipCommand),
    Background,
}

unsafe fn show_audio_palette(hwnd: HWND, view: &mut View<'_>) {
    use command_picker::{Entry, Mode, Target};
    use AudioPaletteAction::{Background, Button, Clip, Transport as MoveOrReport};
    let Contents::Audio(audio) = &mut view.contents else { return; };
    let state = audio.snapshot();
    let mut actions = Vec::new();
    let mut add = |action, name: &str, shortcut: &str| {
        let label = if shortcut.is_empty() { name.to_owned() } else { format!("{name} – {shortcut}") };
        let target = Target::Choice(actions.len());
        actions.push((Entry { target, label, search_name: Some(name.to_owned()) }, action));
    };
    if IsWindowEnabled(view.play) != 0 {
        let name = match state.status {
            PlaybackStatus::Playing => "Wstrzymaj",
            PlaybackStatus::Paused => "Wznów",
            _ => "Odtwórz",
        };
        add(Button(PLAY), name, "Spacja");
    }
    if Transport::Stop.available(&state) {
        add(Button(STOP), "Zatrzymaj", "");
    }
    if matches!(state.status, PlaybackStatus::Playing | PlaybackStatus::Paused) {
        add(Background, "Wróć na listę i odtwarzaj w tle", "Shift+F3");
    }
    for (binding, command, name) in AUDIO_SHORTCUTS {
        if command.available(&state) {
            add(MoveOrReport(command), name, &binding.label().unwrap_or_default());
        }
    }
    if state.can_seek {
        for digit in 0..=9 {
            let percent = digit * 10;
            add(MoveOrReport(Transport::SeekPercent(percent)), &format!("Skocz do {percent} procent"), &digit.to_string());
        }
    }
    for command in audio.available_clip_commands(state.can_seek) {
        let shortcut = command.chord().and_then(KeyChord::label).unwrap_or_default();
        add(Clip(command), command.label(), &shortcut);
    }
    if let Some(bindings) = view.conversion {
        add(Button(CONVERT_PREVIEW), "Konwertuj nagranie…", &audio_conversion_keys(bindings, audio.clip.is_some()));
    }
    if audio.tag_path().is_some(){add(Button(TAGS),audio_tags::NAME,tag_shortcut(view.bindings));}
    add(Button(SHORTCUTS), "Pomoc odtwarzacza", "F1");
    let entries: Vec<_> = actions.iter().map(|(entry, _)| entry.clone()).collect();
    match command_picker::show_palette_in_mode(hwnd, Mode::AudioActions, &entries, view.nvda, |_| None) {
        Ok(Some(Target::Choice(index))) => match actions.get(index).map(|(_, action)| *action) {
            Some(Button(id)) => { PostMessageW(hwnd, WM_COMMAND, usize::from(id), 0); }
            Some(MoveOrReport(command)) => {
                let state = audio.snapshot();
                if let Some(text) = state.time_report(command, view.detailed) {
                    view.nvda.speak(&text);
                } else if command.available(&state) {
                    audio.control(command);
                }
            }
            Some(Clip(command)) => view.pending_clip = audio.clip_command(command, hwnd, view.nvda),
            Some(Background) => {
                if matches!(audio.snapshot().status, PlaybackStatus::Playing | PlaybackStatus::Paused) {
                    audio.keep_playing = true;
                    view.ended = true;
                }
            }
            None => {}
        },
        Ok(_) => {}
        Err(error) => view.nvda.speak(&error),
    }
}

unsafe fn pick_clip_command(owner: HWND, contents: &Contents, nvda: &NvdaController) -> Option<ClipCommand> {
    use command_picker::{Entry, Mode, Target};
    let Contents::Audio(audio) = contents else { return None; };
    let actions: Vec<_> = audio.available_clip_commands(audio.snapshot().can_seek).collect();
    let entries: Vec<_> = actions.iter().enumerate()
        .map(|(index, action)| Entry { target: Target::Choice(index), label: action.caption(), search_name: None })
        .collect();
    let Some(first) = entries.first() else {
        nvda.speak("Uruchom odtwarzanie, aby ustawić granice fragmentu.");
        return None;
    };
    match command_picker::show_at(owner, Mode::AudioClipCommands, &entries, Some(first.target), nvda) {
        Ok(Some(Target::Choice(index))) => actions.get(index).copied(),
        Ok(_) => None,
        Err(error) => {
            nvda.speak(&error);
            None
        }
    }
}

unsafe fn handle_clip_key(
    window: HWND, help: &mut bool, save: &mut Option<ClipCommand>, audio: &mut AudioSession,
    key: u16, modifiers: Modifiers, repeated: bool, bindings: &shortcut_bindings::Bindings,
    conversion: Option<&shortcut_bindings::Bindings>, nvda: &NvdaController,
) -> bool {
    let chord = KeyChord::new(key, modifiers);
    if chord == CLIP_HELP_CHORD || (*help && key == VK_ESCAPE && modifiers == Modifiers::NONE) {
        if !repeated {
            *help = !*help;
            nvda.speak(if *help { "Pomoc skrótów fragmentu włączona." } else { "Pomoc skrótów fragmentu wyłączona." });
        }
        return true;
    }
    if *help {
        if !repeated {
            if let Some(command) = ClipCommand::from_chord(chord) {
                let clip = audio.clip.as_ref().unwrap();
                let mut label = command.caption();
                if let Some(reason) = command.unavailable(clip, audio.snapshot().can_seek, audio.can_prepare_clip()) {
                    label.push_str(&format!(". {reason}"));
                }
                nvda.speak(&label);
            } else if chord == HELP_CHORD {
                show_audio_help(window, audio, nvda, bindings, conversion);
            } else if let Some(bindings) = conversion
                && (!(modifiers.control && modifiers.alt) || left_alt_only())
                && bindings.action_for_key(key, modifiers) == Some(PanelAction::ConvertDocument)
                && !audio_conversion_overlaps(chord, true)
            {
                nvda.speak("Konwertuj nagranie.");
            }
        }
        return true;
    }
    if let Some(command) = ClipCommand::from_chord(chord) {
        if !repeated {
            *save = audio.clip_command(command, window, nvda);
        }
        return true;
    }
    false
}

fn text_preview_help(conversion: Option<&shortcut_bindings::Bindings>) -> Vec<String> {
    let mut lines = vec![
        "Strzałki – czytaj tekst. Ctrl+C – skopiuj zaznaczony tekst.".to_owned(),
        "Tab – przejdź do przycisków. Escape – zamknij podgląd.".to_owned(),
    ];
    if let Some(bindings) = conversion {
        let label = bindings.chords(PanelAction::ConvertDocument).into_iter()
            .filter(|&chord| chord != HELP_CHORD)
            .filter_map(KeyChord::label).collect::<Vec<_>>().join(", ");
        if !label.is_empty() {
            lines.push(format!("{label} – konwertuj dokument. Po konwersji lub anulowaniu wrócisz do podglądu."));
        }
        lines.push("Tab – przejdź do przycisku „Konwertuj…”. Dla wyniku Markdown możesz wybrać kodowanie i końce wierszy.".to_owned());
    }
    lines
}

unsafe fn show_text_preview_help(owner: HWND, nvda: &NvdaController, conversion: Option<&shortcut_bindings::Bindings>) {
    show_info_prompt(owner, "Skróty podglądu tekstu", text_preview_help(conversion), Some(nvda));
}

unsafe fn show_audio_help(
    owner: HWND, audio: &AudioSession, nvda: &NvdaController, bindings: &shortcut_bindings::Bindings,
    conversion: Option<&shortcut_bindings::Bindings>,
) {
    let mut lines = shortcut_help(&audio.snapshot());
    if audio.tag_path().is_some(){
        let key=tag_shortcut(bindings);
        lines.push(format!("{} – {} {}",if key.is_empty(){"Przycisk"}else{key},audio_tags::NAME,audio_tags::HELP));
    }
    if audio.clip.is_some() {
        let can_seek = audio.snapshot().can_seek;
        lines.extend(audio.available_clip_commands(can_seek)
            .filter(|action| action.chord().is_some()).map(ClipCommand::caption));
        if audio.can_prepare_clip() {
            lines.push("W menu Fragment wybierz „Przygotuj nagranie do zaznaczania”, aby pobrać plik do przewijania.".into());
        } else if !can_seek {
            lines.push("Uruchom odtwarzanie, aby ustawić granice fragmentu.".into());
        }
        if audio.clip.as_ref().is_some_and(|clip| clip.edit_version.is_some()) {
            lines.push("Po ustawieniu I i O możesz wyciąć fragment przez Ctrl+X. Potwierdź wycięcie lub naciśnij Escape, aby pozostawić plik.".into());
        }
        lines.push("Przycisk Fragment otwiera polecenia fragmentu. Dostępne czynności są też bezpośrednio w palecie odtwarzacza.".into());
        lines.push("Ctrl+F1 – włącz lub wyłącz objaśnianie skrótów fragmentu.".into());
    }
    if let Some(bindings) = conversion {
        let keys = audio_conversion_keys(bindings, audio.clip.is_some());
        if !keys.is_empty() {
            lines.push(format!("{keys} – konwertuj nagranie. Po konwersji lub anulowaniu wrócisz do odtwarzacza."));
        }
        lines.push("Tab – przejdź do przycisku Konwertuj nagranie.".into());
    }
    let palette = bindings.labels(PanelAction::CommandPalette);
    if !palette.is_empty() {
        lines.push(format!("{palette} – otwórz paletę poleceń odtwarzacza."));
    }
    show_info_prompt(owner, "Skróty odtwarzacza", lines, Some(nvda));
}

fn audio_conversion_keys(bindings: &shortcut_bindings::Bindings, has_clip: bool) -> String {
    bindings.chords(PanelAction::ConvertDocument).into_iter()
        .filter(|&chord| !audio_conversion_overlaps(chord, has_clip))
        .filter_map(KeyChord::label).collect::<Vec<_>>().join(", ")
}

fn audio_conversion_overlaps(chord: KeyChord, has_clip: bool) -> bool {
    [HELP_CHORD, PLAY_CHORD, BACKGROUND_CHORD, ANNOUNCEMENTS_CHORD].contains(&chord)
        || AUDIO_SHORTCUTS.iter().any(|(transport, _, _)| *transport == chord)
        || (has_clip && (ClipCommand::from_chord(chord).is_some() || chord == CLIP_HELP_CHORD))
}

unsafe extern "system" fn window_proc(
    hwnd: HWND,
    msg: u32,
    wparam: WPARAM,
    lparam: LPARAM,
) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            let data = &*(lparam as *const CREATESTRUCTW);
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, data.lpCreateParams as isize);
            return DefWindowProcW(hwnd, msg, wparam, lparam);
        }
        WM_NCDESTROY => {
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0);
        }
        _ => {}
    }
    let ptr = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as *mut View<'_>;
    if let Some(view) = ptr.as_mut() {
        match msg {
            WM_CREATE => {
                if create_controls(hwnd, view) {
                    return 0;
                }
                return -1;
            }
            WM_TIMER if wparam == TIMER => {
                update_audio(view);
                return 0;
            }
            CLIP_START_POSITION | CLIP_END_POSITION => {
                if let Contents::Audio(audio) = &mut view.contents
                    && audio.id as usize == wparam
                    && let Some(clip) = audio.clip.as_mut()
                {
                    let point = if msg == CLIP_START_POSITION { ClipPoint::Start } else { ClipPoint::End };
                    if lparam < 0 {
                        view.nvda.speak("Nie udało się odczytać bieżącej pozycji nagrania.");
                    } else {
                        match clip.mark(point, lparam as u64) {
                            Ok(speech) => view.nvda.speak(&speech),
                            Err(reason) => view.nvda.speak(reason),
                        }
                    }
                }
                return 0;
            }
            WM_CLOSE => {
                view.ended = true;
                KillTimer(hwnd, TIMER);
                return 0;
            }
            WM_COMMAND if hiword(wparam as u32) == BN_CLICKED as u16 => {
                let id = loword(wparam as u32);
                if id == CLOSE {
                    view.ended = true;
                    KillTimer(hwnd, TIMER);
                    return 0;
                }
                if id == CONVERT_PREVIEW && view.conversion.is_some() {
                    view.convert = true;
                    return 0;
                }
                if let Contents::Audio(audio) = &mut view.contents {
                    match id {
                        PLAY => audio.play_or_pause(),
                        STOP => audio.stop(),
                        BACK => audio.control(Transport::Seek(-10)),
                        FORWARD => audio.control(Transport::Seek(10)),
                        POSITION => view.nvda.speak(&audio.snapshot().text()),
                        TAGS if audio.tag_path().is_some() => {view.edit_tags=true;return 0;}
                        CLIP_MENU if audio.clip.is_some() => {
                            view.clip_menu = true;
                            return 0;
                        }
                        SHORTCUTS => {
                            show_audio_help(hwnd, audio, view.nvda, view.bindings, view.conversion);
                            return 0;
                        }
                        AUDIO_ANNOUNCEMENTS => {
                            view.announce_audio = SendMessageW(view.announcements_check, BM_GETCHECK, 0, 0) as usize == BST_CHECKED;
                        }
                        _ => {}
                    }
                    update_audio(view);
                }
                return 0;
            }
            _ => {}
        }
    }
    DefWindowProcW(hwnd, msg, wparam, lparam)
}

unsafe fn create_controls(hwnd: HWND, view: &mut View<'_>) -> bool {
    let font = GetStockObject(DEFAULT_GUI_FONT) as WPARAM;
    let control = |class: &str, title: &str, id: u16, style: u32, rect: [i32; 4]| {
        let [left, top, width, height] = rect;
        let handle = CreateWindowExW(
            0,
            wide(class).as_ptr(),
            wide(title).as_ptr(),
            WS_CHILD | WS_VISIBLE | style,
            left,
            top,
            width,
            height,
            hwnd,
            usize::from(id) as HMENU,
            GetModuleHandleW(null()),
            null_mut(),
        );
        if !handle.is_null() {
            SendMessageW(handle, WM_SETFONT, font, 1);
        }
        handle
    };
    let button = |label: &str, id, rect| {
        control("BUTTON", label, id, WS_TABSTOP | BS_PUSHBUTTON as u32, rect)
    };
    match &view.contents {
        Contents::Text(text) => {
            control("STATIC", TEXT_FIELD_NAME, 0, 0, [12, 12, 640, 22]);
            view.text_field = control(
                "EDIT",
                "",
                TEXT_FIELD,
                WS_TABSTOP
                    | WS_BORDER
                    | WS_HSCROLL
                    | WS_VSCROLL
                    | (ES_MULTILINE | ES_READONLY | ES_AUTOHSCROLL | ES_AUTOVSCROLL) as u32,
                [12, 36, 644, 345],
            );
            // Set the document after creation because the initial window caption has a smaller limit.
            if view.text_field.is_null()
                || SetWindowTextW(view.text_field, wide(text).as_ptr()) == 0
            {
                return false;
            }
            view.controls.push(view.text_field);
            if view.conversion.is_some() {
                view.controls.push(button("Konwertuj…", CONVERT_PREVIEW, [404, 392, 130, 30]));
            }
            view.controls.push(button("Zamknij", CLOSE, [546, 392, 110, 30]));
        }
        Contents::Audio(audio) => {
            view.status = control("msctls_statusbar32", "Gotowe do odtwarzania", 0, 0, [12, 15, 644, 38]);
            view.play = button("Odtwórz", PLAY, [12, 65, 110, 32]);
            view.stop = button("Zatrzymaj", STOP, [130, 65, 110, 32]);
            view.back = button("Cofnij 10 sekund", BACK, [248, 65, 138, 32]);
            view.forward = button("Dalej o 10 sekund", FORWARD, [394, 65, 145, 32]);
            view.announcements_check = control("BUTTON", AUDIO_ANNOUNCEMENTS_LABEL,
                AUDIO_ANNOUNCEMENTS, WS_TABSTOP | BS_AUTOCHECKBOX as u32, [12, 151, 420, 26]);
            SendMessageW(view.announcements_check, BM_SETCHECK, usize::from(view.announce_audio), 0);
            view.controls.extend([
                view.play,
                view.stop,
                view.back,
                view.forward,
                button("Odczytaj pozycję", POSITION, [12, 112, 145, 32]),
                button("Skróty odtwarzacza (F1)", SHORTCUTS, [165, 112, 195, 32]),
            ]);
            if view.conversion.is_some() {
                view.controls.push(button("Konwertuj nagranie…", CONVERT_PREVIEW, [368, 112, 171, 32]));
            }
            view.controls.push(view.announcements_check);
            if audio.clip.is_some() {
                view.controls.push(button("Fragment…", CLIP_MENU, [12, 190, 155, 32]));
                if audio.tag_path().is_some(){view.controls.push(button(audio_tags::NAME,TAGS,[175,190,160,32]));}
            }
            view.controls.push(button("Zamknij", CLOSE, [546, 151, 110, 32]));
            update_audio(view);
            SetTimer(hwnd, TIMER, 250, None);
        }
    }
    view.controls.iter().all(|control| !control.is_null())
}

unsafe fn update_audio(view: &mut View<'_>) {
    let Contents::Audio(audio) = &view.contents else {
        return;
    };
    let state = audio.snapshot_for_display();
    if let Some(feedback) = state.control_feedback.as_ref().and_then(|feedback| feedback.spoken(view.announce_audio)) {
        view.nvda.speak(feedback);
    }
    let text = state.bar_text();
    if view.previous_text == text {
        return;
    }
    let announce = view.previous_status != state.status;
    view.previous_status = state.status;
    view.previous_text = text;
    SendMessageW(view.status, windows_sys::Win32::UI::Controls::SB_SETTEXTW,
        0, wide(&view.previous_text).as_ptr() as LPARAM);
    let label = if state.status == PlaybackStatus::Playing {
        "Wstrzymaj"
    } else if state.status == PlaybackStatus::Paused {
        "Wznów"
    } else {
        "Odtwórz"
    };
    if read_window_text(view.play) != label {
        SetWindowTextW(view.play, wide(label).as_ptr());
    }
    let playing = state.status == PlaybackStatus::Playing;
    let loading = state.status == PlaybackStatus::Loading;
    let paused = state.status == PlaybackStatus::Paused;
    let focus = GetFocus();
    EnableWindow(
        view.play,
        i32::from(!loading && (!playing || state.can_pause)),
    );
    EnableWindow(view.stop, i32::from(playing || paused || loading));
    EnableWindow(view.back, i32::from(state.can_seek));
    EnableWindow(view.forward, i32::from(state.can_seek));
    let restore_play = !loading && std::mem::take(&mut view.restore_play_focus);
    if restore_play && focus == view.stop && IsWindowEnabled(view.play) != 0 {
        SetFocus(view.play);
    } else if view.controls.contains(&focus) && IsWindowEnabled(focus) == 0 {
        let next = if IsWindowEnabled(view.play) != 0 {
            view.play
        } else {
            view.stop
        };
        if loading && focus == view.play {
            view.restore_play_focus = true;
        }
        SetFocus(next);
    }
    if announce && (view.announce_audio || state.status == PlaybackStatus::Failed) {
        view.nvda.speak(&state.status_text());
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tag_editor_uses_only_local_music_and_respects_custom_bindings() {
        let path = std::env::temp_dir().join("test.mp3");
        let (sender, _commands) = std::sync::mpsc::channel();
        let mut audio = AudioSession::new(1, MediaPreviewSource::Local {
            path: path.clone(), name: "Próba".into(),
        }, sender, None, true, None);
        let mut bindings = shortcut_bindings::Bindings::default();
        assert_eq!(tag_shortcut(&bindings), audio_tags::KEY);
        assert_eq!(TAG_CHORD.label().as_deref(), Some(audio_tags::KEY));
        assert_eq!(audio.tag_path(), Some(path.as_path()));
        bindings.replace(PanelAction::CommandPalette, vec![TAG_CHORD]);
        assert_eq!(tag_shortcut(&bindings), "");
        audio.source = MediaPreviewSource::Local { path: path.with_extension("wav"), name: "Próba".into() };
        assert!(audio.tag_path().is_none());
        audio.source = MediaPreviewSource::Local { path: path.with_extension("flac"), name: "Próba".into() };
        assert!(audio.tag_path().is_some());
        audio.clip = None;
        assert!(audio.tag_path().is_none());
    }

    #[test]
    fn text_preview_help_offers_conversion_only_with_a_working_binding() {
        let bindings = shortcut_bindings::Bindings::default();
        let basic = text_preview_help(None);
        assert!(basic.iter().any(|line| line.contains("Ctrl+C")));
        assert!(basic.iter().any(|line| line.contains("Escape")));
        let conversion = text_preview_help(Some(&bindings));
        assert_eq!(&conversion[..basic.len()], basic.as_slice());
        let label = bindings.labels(PanelAction::ConvertDocument);
        assert!(conversion[basic.len()].starts_with(&format!("{label} – konwertuj")));
        assert_eq!(bindings.action_for_key(u16::from(b'K'), Modifiers::ALT_SHIFT),
            Some(PanelAction::ConvertDocument));
        let mut unassigned = bindings;
        unassigned.replace(PanelAction::ConvertDocument, Vec::new());
        let button_only = text_preview_help(Some(&unassigned));
        assert_eq!(&button_only[..basic.len()], basic.as_slice());
        assert_eq!(button_only.len(), basic.len() + 1);
        assert!(button_only.last().unwrap().contains("przycisku „Konwertuj"));
        unassigned.replace(PanelAction::ConvertDocument, vec![HELP_CHORD]);
        assert_eq!(text_preview_help(Some(&unassigned)), button_only);
    }


    #[test]
    #[ignore = "requires FFmpeg and FFprobe"]
    fn audio_cut_shortcut_menu_help_and_dispatch_share_selection() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("fragment.wav");
        fs::write(&path, b"fixture").unwrap();
        let (sender, _commands) = std::sync::mpsc::channel();
        let mut audio = AudioSession::new(1, MediaPreviewSource::Local {
            path: path.clone(), name: "Próba".into(),
        }, sender, None, true, None);
        let key = KeyChord::new(b'X'.into(), Modifiers::CONTROL);
        let action = ClipCommand::from_chord(key).unwrap();
        assert!(action == ClipCommand::Cut);
        assert!(action.caption().starts_with("Ctrl+X – Wytnij fragment"));
        assert!(audio_conversion_overlaps(key,true));
        assert!(!audio.available_clip_commands(true).any(|c| c==action));
        let clip = audio.clip.as_mut().unwrap();
        clip.mark(ClipPoint::Start,50).unwrap();
        clip.mark(ClipPoint::End,500).unwrap();
        assert!(audio.available_clip_commands(true).any(|c| c==action));
        let mut pending = None;
        let bindings = shortcut_bindings::Bindings::default();
        for (in_help, repeated) in [(true,false),(false,true),(false,false)] {
            let mut help = in_help;
            unsafe { assert!(handle_clip_key(null_mut(), &mut help, &mut pending, &mut audio,
                b'X'.into(), Modifiers::CONTROL, repeated, &bindings, None, &NvdaController::silent())); }
            assert_eq!(pending.take()==Some(action), !in_help && !repeated);
        }
        audio.clip.as_mut().unwrap().edit_version = None;
        assert!(!audio.available_clip_commands(true).any(|c| c==action));
        assert!(audio.available_clip_commands(true).any(|c| c==ClipCommand::Save));
    }
    #[test]
    fn audio_conversion_help_and_palette_respect_the_fragment_shortcuts() {
        let mut bindings = shortcut_bindings::Bindings::default();
        assert_eq!(audio_conversion_keys(&bindings, true), bindings.labels(PanelAction::ConvertDocument));
        let save_fragment = KeyChord::new(u16::from(b'S'), Modifiers::CONTROL);
        bindings.replace(PanelAction::ConvertDocument, vec![save_fragment]);
        assert!(ClipCommand::from_chord(save_fragment).is_some());
        assert_eq!(audio_conversion_keys(&bindings, true), "");
        assert_eq!(audio_conversion_keys(&bindings, false), "Ctrl+S");
    }

    #[test]
    fn text_preview_says_first_that_the_encoding_was_guessed() {
        let preview = format_text_preview(b"\x8cwi\xeato\ndrugi".to_vec(), false);
        assert!(preview.starts_with("Uwaga: ") && preview.ends_with("\r\n\r\nŚwięto\r\ndrugi"), "{preview}");
        let xml = b"<?xml version=\"1.0\" encoding=\"iso-8859-2\"?>\xb6".to_vec();
        assert_eq!(format_text_preview(xml, true), "<?xml version=\"1.0\" encoding=\"iso-8859-2\"?>ś");
    }

    #[test]
    fn text_preview_accepts_utf8_and_utf16_boms() {
        let text = "Zażółć";
        assert_eq!(
            decode([&[0xef, 0xbb, 0xbf], text.as_bytes()].concat().as_slice(), false, false).text,
            text
        );
        let data = [
            vec![0xff, 0xfe],
            text.encode_utf16().flat_map(u16::to_le_bytes).collect(),
        ]
        .concat();
        assert_eq!(decode(&data, false, false).text, text);
    }

    #[test]
    fn remote_text_writer_keeps_only_the_prefix_and_detects_cancellation() {
        let buffer = Arc::new(Mutex::new(Vec::new()));
        let canceled = Arc::new(AtomicBool::new(false));
        let mut writer = PrefixWriter {
            buffer: Arc::clone(&buffer),
            canceled: Arc::clone(&canceled),
            limit: TEXT_LIMIT,
        };
        writer.write_all(&vec![b'a'; TEXT_LIMIT]).unwrap();
        assert_eq!(writer.write(b"bc").unwrap(), 1);
        assert!(writer.write(b"c").is_err());
        let preview = format_text_preview(buffer.lock().unwrap().clone(), false);
        assert!(preview.starts_with("Uwaga: plik jest za długi na podgląd."));
        assert!(preview.ends_with("a\r\n\r\nPokazano początek pliku."));
        canceled.store(true, Ordering::Relaxed);
        assert!(writer.write(b"x").is_err());
    }

    #[test]
    fn preview_position_preferences_default_off_and_times_are_short() {
        let options = ViewOptions::default();
        assert!(!options.text_resume && !options.audio_resume);
        let mut state = Snapshot::new(PlaybackStatus::Playing);
        state.duration = Some(150);
        state.position = Some(60);
        assert_eq!(state.time_report(Transport::TimeRemaining, false).as_deref(), Some("1:30"));
        assert_eq!(state.time_report(Transport::TimeTotal, false).as_deref(), Some("2:30"));
        assert!(!state.text().contains("kb/s"));
    }

    #[test]
    fn failed_playback_gives_a_short_reason_in_f3_and_without_a_window_in_the_list() {
        let bass = format!("BASS nie otworzył pliku: {}", bass_error_message(41));
        let reason = playback_failure(Some(&bass), "nie udało się uruchomić ffplay");
        assert_eq!(reason, "Podgląd nie obsługuje formatu tego pliku.");
        assert_eq!(playback_failure(None, "Brak ffplay."), "Brak ffplay.");
        let state = Snapshot::failed(&reason);
        assert_eq!(state.bar_text(), "Nie udało się odtworzyć pliku. Podgląd nie obsługuje formatu tego pliku.");
        assert_eq!(state.text(), state.bar_text());

        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.media_preview = Some(MediaPreviewController::start(null_mut()));
        let preview = app.media_preview.as_mut().unwrap();
        preview.enabled = true;
        preview.follow_selection = true;
        preview.current_id = Some(77);
        preview.event_sender.send(MediaPreviewEvent::Error { id: 77, message: reason }).unwrap();
        // An error window would block this call.
        app.process_media_preview_messages();
        assert_eq!(app.status_line, "Nie można odtworzyć. Podgląd nie obsługuje formatu tego pliku.");
        assert!(app.media_preview.as_ref().unwrap().enabled);
    }

    #[test]
    fn a_finished_background_track_no_longer_counts_as_playing() {
        let mut preview = MediaPreviewController::start(null_mut());
        for follows in [false, true] {
            preview.enabled = true;
            preview.follow_selection = follows;
            preview.current_id = Some(5);
            preview.mark_finished(4);
            assert!(preview.enabled);
            preview.mark_finished(5);
            assert_eq!(preview.enabled, follows);
        }
    }

    #[test]
    fn playback_position_has_a_stable_readable_format() {
        let mut state = Snapshot::new(PlaybackStatus::Paused);
        state.position = Some(65);
        state.duration = Some(3677);
        assert_eq!(state.text(), "Wstrzymano, 1:05 z 1:01:17");
    }

    #[test]
    fn audio_bar_bitrate_first_even_with_announcements_off() {
        let mut state = Snapshot::new(PlaybackStatus::Playing);
        assert_eq!(state.bar_text(), "Odtwarzanie");
        state.position = Some(65);
        state.duration = Some(180);
        state.bitrate = Some(128);
        assert_eq!(state.bar_text(), "128 kbps, 1:05 z 3:00, Odtwarzanie");
        assert!(shortcut_help(&state).iter().any(|line| line.starts_with("NVDA+End")));
        assert!(state.transport_feedback(Transport::Seek(5), true).unwrap().spoken(false).is_none());
        state.status = PlaybackStatus::Paused;
        state.bitrate = Some(0);
        state.rate = Some(100);
        assert_eq!(state.bar_text(), "1:05 z 3:00, Wstrzymano, 1,00×, normalna prędkość");
        state.position = None;
        assert!(state.bar_text().starts_with("Czas trwania 3:00, Wstrzymano"));
    }

    #[test]
    fn optional_playback_reports_use_the_players_own_setting() {
        let mut state = Snapshot::new(PlaybackStatus::Paused);
        state.position = Some(36);
        state.duration = Some(120);
        let position = state.transport_feedback(Transport::Seek(5), true).unwrap();
        assert_eq!(position.spoken(false), None);
        assert_eq!(position.spoken(true), Some("Pozycja 0:36"));
        let percent = state.transport_feedback(Transport::SeekPercent(50), true).unwrap();
        assert_eq!(percent.spoken(false), None);
        assert_eq!(percent.spoken(true), Some("50 procent"));
        let error = state.transport_feedback(Transport::Seek(5), false).unwrap();
        assert!(error.spoken(false).is_some());
        assert_eq!(state.time_report(Transport::TimeElapsed, false).as_deref(), Some("0:36"));
        state.bitrate = Some(320);
        assert!(state.text().contains("320 kb/s"));
        assert_eq!(state.time_report(Transport::TimeElapsed, true).as_deref(), Some("Upłynęło 0:36"));
        let toggle = ANNOUNCEMENTS_CHORD.label().unwrap();
        assert!(shortcut_help(&state).iter().any(|entry| entry.starts_with(&toggle)));
    }

    #[test]
    fn playback_shortcuts_and_help_agree_with_the_source_capabilities() {
        let cases = [
            (VK_LEFT, Modifiers::NONE, Transport::Seek(-5)),
            (VK_RIGHT, Modifiers::NONE, Transport::Seek(5)),
            (VK_LEFT, Modifiers::CONTROL, Transport::Seek(-30)),
            (VK_RIGHT, Modifiers::CONTROL, Transport::Seek(30)),
            (VK_LEFT, Modifiers::SHIFT, Transport::Seek(-60)),
            (VK_RIGHT, Modifiers::SHIFT, Transport::Seek(60)),
            (VK_LEFT, LEFT_ALT_CONTROL, Transport::Seek(-300)),
            (VK_RIGHT, LEFT_ALT_CONTROL, Transport::Seek(300)),
            (VK_OEM_COMMA, Modifiers::SHIFT, Transport::ChangeRate(-10)),
            (VK_OEM_PERIOD, Modifiers::SHIFT, Transport::ChangeRate(10)),
            (VK_OEM_PERIOD, Modifiers::CONTROL, Transport::ResetRate),
            (VK_HOME, Modifiers::NONE, Transport::SeekPercent(0)),
            (VK_END, Modifiers::NONE, Transport::SeekBeforeEnd(30)),
            (u16::from(b'E'), CONTROL_SHIFT, Transport::TimeElapsed),
            (u16::from(b'R'), CONTROL_SHIFT, Transport::TimeRemaining),
            (u16::from(b'T'), CONTROL_SHIFT, Transport::TimeTotal),
        ];
        let mut state = Snapshot::new(PlaybackStatus::Playing);
        let external_player_help = shortcut_help(&state);
        state.rate = Some(100);
        let restricted_seek_help = shortcut_help(&state);
        state.can_seek = true;
        state.position = Some(30);
        state.duration = Some(120);
        let local_file_help = shortcut_help(&state);
        for (key, mods, command) in cases {
            let label = KeyChord::new(key, mods).label().unwrap();
            let entry = format!("{label} – ");
            assert_eq!(audio_transport(key, mods, true), Some(command));
            assert!(!external_player_help.iter().any(|line| line.starts_with(&entry)));
            assert_eq!(restricted_seek_help.iter().any(|line| line.starts_with(&entry)),
                matches!(command, Transport::ChangeRate(_) | Transport::ResetRate));
            assert!(local_file_help.iter().any(|line| line.starts_with(&entry)));
        }
        assert_eq!(audio_transport(VK_RIGHT, LEFT_ALT_CONTROL, false), None);
        assert_eq!(audio_transport(VK_OEM_PERIOD, Modifiers::NONE, false), None);
        assert_eq!(rate_label(90), "0,90×, wolniej");
        assert_eq!(rate_label(100), "1,00×, normalna prędkość");
        assert_eq!(rate_label(110), "1,10×, szybciej");
        assert_eq!(audio_transport(u16::from(b'5'), Modifiers::NONE, false), Some(Transport::SeekPercent(50)));
        assert_eq!(state.time_report(Transport::TimeRemaining, true).as_deref(), Some("Pozostało 1:30"));
    }
}

#[test]
fn old_polish_and_split_unicode() {
    let s = "Zażółć gęślą jaźń\rŁódź";
    for p in crate::polish_text::Legacy::ALL {
        let bytes = p.encode(s).unwrap();
        assert_eq!(decode(&bytes, false, false).text, s);
        assert!(format_text_preview(bytes, false).ends_with(&s.replace('\r', "\r\n")));
    }
    assert_eq!(decode(b"ABC\xf0\x9f", false, true).text, "ABC");
    assert!(decode(b"\xff\xfe\x00", false, false).warning.is_some());
    assert!(decode(b"\xef\xbb\xbf\xff", false, false).warning.is_some());
}

struct ContextIndex {
    compact: String,
    offsets: Vec<(usize, i32)>,
    len: i32,
}
impl ContextIndex {
    fn new(text: &str) -> Self {
        let mut compact = String::new();
        let mut offsets = Vec::new();
        let mut len = 0;
        for c in text.chars() {
            if !c.is_whitespace() && c != '\u{ad}' {
                offsets.push((compact.len(), len));
                compact.push(c);
            }
            len += c.len_utf16() as i32;
        }
        Self { compact, offsets, len }
    }
    fn at(&self, index: usize) -> (usize, i32) {
        self.offsets
            .get(index)
            .copied()
            .unwrap_or((self.compact.len(), self.len))
    }
    fn capture(&self, pos: i32) -> Option<(String, String, i32)> {
        if !(0..=self.len).contains(&pos) || self.offsets.len() < 8 {
            return None;
        }
        let i = self.offsets.partition_point(|&(_, p)| p < pos);
        let (b, p) = self.at(i);
        let left = self.at(i.saturating_sub(24)).0;
        let right = self.at(i + 32).0;
        Some((
            self.compact[left..b].to_owned(),
            self.compact[b..right].to_owned(),
            p - pos,
        ))
    }
    fn locate(&self, ctx: &(String, String, i32), old: i32) -> Option<i32> {
        if self.capture(old).as_ref() == Some(ctx) {
            return Some(old);
        }
        let (before, after, gap) = ctx;
        let needle = format!("{before}{after}");
        if needle.chars().count() < 8 {
            return None;
        }
        let found = self.compact.find(&needle)?;
        if self.compact.rfind(&needle) != Some(found) {
            return None;
        }
        let at = found + before.len();
        let i = self.offsets.binary_search_by_key(&at, |v| v.0).unwrap_or_else(|i| i);
        let (_, pos) = self.at(i);
        let prev = if i == 0 {
            0
        } else {
            let (b, p) = self.at(i - 1);
            p + self.compact[b..].chars().next()?.len_utf16() as i32
        };
        Some(pos.saturating_sub((*gap).max(0)).clamp(prev, pos))
    }
}

#[test]
fn edit_context_recovers_crlf_position() {
    let s = "Opis\r\nŻółte jabłko i gruszka.";
    let index = ContextIndex::new(s);
    let context = index.capture(6).unwrap();
    let moved = format!("📕\r\n{s}");
    assert_eq!(ContextIndex::new(&moved).locate(&context, 6), Some(10));
    assert_eq!(ContextIndex::new(&moved.repeat(2)).locate(&context, 6), None);
}

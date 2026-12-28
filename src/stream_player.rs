use super::*;
use std::os::windows::io::OwnedHandle;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_ESCAPE, VK_RETURN};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    BS_AUTOCHECKBOX, WM_SETFONT, WM_TIMER, WS_EX_APPWINDOW, WS_MINIMIZEBOX,
};

#[derive(Serialize, Deserialize)]
pub(super) enum Source {
    Direct {
        url: String,
        login: Option<(String, String)>,
    },
    Service(downloads::Item),
}

#[derive(Serialize, Deserialize)]
struct Request {
    source: Source,
    folder: PathBuf,
    record: bool,
}

pub(super) fn launch(source: Source, folder: PathBuf, record: bool) -> io::Result<()> {
    // Don't put the user's credentials or signed stream address on the command line.
    let mut child = Command::new(std::env::current_exe()?)
        .arg("--stream-player")
        .stdin(Stdio::piped())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .creation_flags(CREATE_NO_WINDOW_FLAG)
        .spawn()?;
    serde_json::to_writer(
        child.stdin.take().unwrap(),
        &Request {
            source,
            folder,
            record,
        },
    )?;
    Ok(())
}

type Put = unsafe extern "system" fn(BassHandle, *const u8, u32) -> u32;
type Create = unsafe extern "system" fn(u32, u32, u32, usize, *mut c_void) -> BassHandle;

// Only the playback thread touches BASS. Bounded pipes apply back pressure when paused.
pub(super) struct AudioPipe {
    _jobs: Vec<OwnedHandle>,
    pcm: Receiver<Vec<u8>>,
    put: Put,
    ended: bool,
}

fn decoder() -> io::Result<Command> {
    let mut ff = Command::new(downloads::ffmpeg()?);
    ff.args(["-nostdin", "-loglevel", "quiet", "-hide_banner"])
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::null());
    Ok(ff)
}

fn feed_service(
    ff: &mut Command,
    item: &downloads::Item,
    preview: bool,
) -> io::Result<OwnedHandle> {
    let (mut yt, _file) = downloads::yt_command()?;
    let format = if preview {
        "bestaudio/best"
    } else {
        "best/bestaudio"
    };
    yt.args(["--no-progress", "-f", format, "-o", "-"]);
    item.select(&mut yt);
    let (mut extractor, job) = downloads::spawn(&mut yt)?;
    ff.stdin(extractor.stdout.take().unwrap()).args([
        "-protocol_whitelist",
        "pipe",
        "-i",
        "pipe:0",
    ]);
    Ok(job)
}

impl AudioPipe {
    pub(super) fn preview(
        item: &downloads::Item,
        bass: &BassRuntime,
        cancel: &AtomicBool,
    ) -> io::Result<(Self, BassHandle)> {
        let mut ff = decoder()?;
        let yt = feed_service(&mut ff, item, true)?;
        Self::start(bass, ff, vec![yt], None, cancel)
    }

    fn start(
        bass: &BassRuntime,
        mut ff: Command,
        mut jobs: Vec<OwnedHandle>,
        record: Option<mpsc::SyncSender<Event>>,
        cancel: &AtomicBool,
    ) -> io::Result<(Self, BassHandle)> {
        ff.args([
            "-map", "0:a:0", "-vn", "-ac", "2", "-ar", "48000", "-f", "s16le", "pipe:1",
        ]);
        if record.is_some() {
            // A second output avoids opening a second network connection (in particular RTP).
            ff.args([
                "-map",
                "0:v:0?",
                "-map",
                "0:a:0",
                "-c:v",
                "copy",
                "-c:a",
                "aac",
                "-b:a",
                "192k",
                "-mpegts_flags",
                "resend_headers",
                "-flush_packets",
                "1",
                "-f",
                "mpegts",
                "pipe:2",
            ])
            .stderr(Stdio::piped());
        }
        let (mut child, job) = downloads::spawn(&mut ff)?;
        jobs.push(job);
        if let Some(tx) = record {
            let mut output = child.stderr.take().unwrap();
            thread::spawn(move || {
                let mut packet = vec![0u8; 188 * 16];
                while let Ok(n) = output.read(&mut packet) {
                    if n == 0 {
                        break;
                    }
                    if tx.send(Event::Data(packet[..n].to_vec())).is_err() {
                        break;
                    }
                }
            });
        }
        let mut output = child.stdout.take().unwrap();
        let (tx, pcm) = mpsc::sync_channel(10);
        thread::spawn(move || {
            let mut buf = vec![0u8; 16384];
            let mut pending = 0;
            while let Ok(n) = output.read(&mut buf[pending..]) {
                if n == 0 {
                    break;
                }
                let end = pending + n;
                let full = end - end % 4;
                if full > 0 && tx.send(buf[..full].to_vec()).is_err() {
                    break;
                }
                buf.copy_within(full..end, 0);
                pending = end - full;
            }
        });
        let start = Instant::now();
        let first = loop {
            if cancel.load(Ordering::Acquire) {
                return Err(io::ErrorKind::Interrupted.into());
            }
            match pcm.recv_timeout(Duration::from_millis(80)) {
                Ok(data) => break data,
                Err(mpsc::RecvTimeoutError::Timeout)
                    if start.elapsed() < Duration::from_secs(75) =>
                {
                    ()
                }
                _ => {
                    return Err(io::Error::other(
                        "Brak dźwięku. Sprawdź adres, dostęp do nagrania i obsługę formatu.",
                    ));
                }
            }
        };
        unsafe {
            let create: Create = load_bass_symbol(&bass._library, b"BASS_StreamCreate\0")?;
            let put: Put = load_bass_symbol(&bass._library, b"BASS_StreamPutData\0")?;
            let stream = create(48000, 2, 0, usize::MAX, null_mut()); // STREAMPROC_PUSH
            if stream == 0 {
                return Err(io::Error::other("Nie można otworzyć strumienia BASS."));
            }
            if put(stream, first.as_ptr(), first.len() as u32) == u32::MAX
                || (bass.channel_play)(stream, 0) == 0
            {
                bass.stop_stream(stream);
                return Err(io::Error::other("Nie można uruchomić odtwarzania."));
            }
            Ok((
                Self {
                    _jobs: jobs,
                    pcm,
                    put,
                    ended: false,
                },
                stream,
            ))
        }
    }

    /// Feeds the stream and returns how long the caller can wait before the next call.
    pub(super) unsafe fn pump(&mut self, stream: BassHandle) -> Duration {
        while !self.ended && (self.put)(stream, null(), 0) < 96000 {
            match self.pcm.try_recv() {
                Ok(data) => {
                    if (self.put)(stream, data.as_ptr(), data.len() as u32) == u32::MAX {
                        break;
                    }
                }
                Err(mpsc::TryRecvError::Empty) => break,
                Err(mpsc::TryRecvError::Disconnected) => {
                    (self.put)(stream, null(), 0x80000000);
                    self.ended = true;
                }
            }
        }
        pump_delay((self.put)(stream, null(), 0))
    }
}

// A quarter of the queued sound (48 kHz, stereo, 16 bits) leaves room for a late wake-up.
fn pump_delay(queued: u32) -> Duration {
    Duration::from_millis(u64::from(queued / 192 / 4).clamp(25, 100))
}

enum Event {
    Start(Option<Duration>, bool),
    Stop,
    Data(Vec<u8>),
    Tag(String),
    Format(&'static str),
    Close,
}

enum Notice {
    Info(String),
    Recording(bool, String),
    End(String),
}

fn duration(text: &str) -> Option<Option<Duration>> {
    let parts = text
        .trim()
        .split(':')
        .map(str::parse::<u64>)
        .collect::<Result<Vec<_>, _>>()
        .ok()?;
    let seconds = match parts.as_slice() {
        [s] => *s,
        [m, s] if *m < 604800 / 60 && *s < 60 => m * 60 + s,
        [h, m, s] if *h <= 168 && *m < 60 && *s < 60 => h * 3600 + m * 60 + s,
        _ => return None,
    };
    (seconds <= 604800).then_some((seconds != 0).then(|| Duration::from_secs(seconds)))
}

struct Recording {
    duration: Option<Duration>,
    started: Option<Instant>,
    split: bool,
    file: Option<fs::File>,
}

fn recording_file(folder: &Path, tag: &str, ext: &str) -> io::Result<fs::File> {
    let stamp = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_millis();
    let label = downloads::safe_name(if tag.is_empty() { "Strumień" } else { tag });
    for n in 0..1000 {
        let path = folder.join(format!("{label} - {}.{ext}", stamp + n));
        match fs::File::create_new(&path) {
            Err(e) if e.kind() == io::ErrorKind::AlreadyExists => continue,
            result => return result,
        }
    }
    Err(io::Error::other("Brak wolnej nazwy nagrania."))
}

fn recorder(folder: PathBuf, mut tag: String, rx: Receiver<Event>, tx: Sender<Notice>) {
    let mut state: Option<Recording> = None;
    let mut ext = "ts";
    let mut carry = Vec::new();
    loop {
        // Only a recording with a time limit has to wake up without an event.
        let left = state.as_ref().and_then(|s| {
            Some(s.duration?.saturating_sub(s.started?.elapsed()))
        });
        let event = match left {
            Some(left) => rx.recv_timeout(left),
            None => rx.recv().map_err(|_| mpsc::RecvTimeoutError::Disconnected),
        };
        if state.as_ref().is_some_and(|s| {
            s.started
                .zip(s.duration)
                .is_some_and(|(t, d)| t.elapsed() >= d)
        }) {
            state = None;
            let _ = tx.send(Notice::Recording(
                false,
                "Upłynął ustawiony czas. Nagrywanie zakończone.".into(),
            ));
        }
        match event {
            Ok(Event::Start(duration, split)) => {
                state = Some(Recording {
                    duration,
                    split,
                    started: None,
                    file: None,
                });
                let _ = tx.send(Notice::Recording(
                    true,
                    "Oczekiwanie na dane do nagrania.".into(),
                ));
            }
            Ok(Event::Format(format)) => ext = format,
            Ok(Event::Stop) if state.is_some() => {
                let saved = state.take().is_some_and(|r| r.started.is_some());
                let _ = tx.send(Notice::Recording(
                    false,
                    if saved {
                        "Nagrywanie zakończone."
                    } else {
                        "Brak danych do zapisania."
                    }
                    .into(),
                ));
            }
            Ok(Event::Tag(next)) if !next.is_empty() && next != tag => {
                tag = next;
                if let Some(record) = &mut state
                    && record.split
                {
                    record.file = None;
                }
                let _ = tx.send(Notice::Info(tag.clone()));
            }
            Ok(Event::Data(bytes)) => {
                // Don't start or end a transport-stream recording halfway through a TS packet.
                carry.extend_from_slice(&bytes);
                let length = if ext == "ts" {
                    carry.len() / 188 * 188
                } else {
                    carry.len()
                };
                if length == 0 {
                    continue;
                }
                if let Some(record) = &mut state {
                    let result = (|| -> io::Result<()> {
                        if record.file.is_none() {
                            record.file = Some(recording_file(&folder, &tag, ext)?);
                            record.started.get_or_insert_with(Instant::now);
                            let _ = tx.send(Notice::Recording(true, format!("Nagrywanie. {tag}")));
                        }
                        record.file.as_mut().unwrap().write_all(&carry[..length])
                    })();
                    if let Err(e) = result {
                        state = None;
                        let _ = tx.send(Notice::Recording(
                            false,
                            format!("Błąd zapisu nagrania: {e}"),
                        ));
                    }
                }
                carry.drain(..length);
            }
            Ok(Event::Close) | Err(mpsc::RecvTimeoutError::Disconnected) => break,
            _ => (),
        }
    }
}

fn icy_title(bytes: &[u8]) -> Option<String> {
    let meta = String::from_utf8_lossy(bytes);
    let start = meta.to_ascii_lowercase().find("streamtitle='")? + 13;
    let title = meta[start..].split_once("';")?.0.trim();
    (!title.is_empty()).then(|| title.chars().take(200).collect())
}

// ICY metadata occupies a length-prefixed block after every metaint audio bytes.
// Feed identical, metadata-free bytes to the recording and decoder.
fn relay(
    mut input: impl Read,
    mut output: impl Write,
    interval: Option<usize>,
    events: &mpsc::SyncSender<Event>,
) -> io::Result<()> {
    let mut buffer = [0; 8192];
    let mut remaining = interval.unwrap_or(usize::MAX);
    loop {
        if remaining == 0 {
            let mut size = [0];
            input.read_exact(&mut size)?;
            let mut block = vec![0; usize::from(size[0]) * 16];
            input.read_exact(&mut block)?;
            if let Some(tag) = icy_title(&block) {
                let _ = events.send(Event::Tag(tag));
            }
            remaining = interval.unwrap();
        }
        let limit = buffer.len().min(remaining);
        let n = input.read(&mut buffer[..limit])?;
        if n == 0 {
            return Ok(());
        }
        if interval.is_some() {
            remaining -= n;
            let _ = events.send(Event::Data(buffer[..n].to_vec()));
        }
        output.write_all(&buffer[..n])?;
    }
}

fn open(
    source: Source,
    bass: &BassRuntime,
    events: mpsc::SyncSender<Event>,
    cancel: &AtomicBool,
) -> io::Result<(AudioPipe, BassHandle)> {
    let mut ff = decoder()?;
    let mut jobs = vec![];
    let mut record = Some(events.clone());
    match source {
        Source::Service(item) => jobs.push(feed_service(&mut ff, &item, false)?),
        Source::Direct { url, login } => {
            let mut link = downloads::parsed_link(&url)
                .ok_or_else(|| io::Error::other("Nieprawidłowy link."))?;
            let mut pipe = false;
            if matches!(link.scheme(), "http" | "https") {
                let mut response = downloads::request(link.clone(), login.as_ref(), true)?;
                if !response.status().is_success() {
                    return Err(io::Error::other(format!("HTTP {}", response.status())));
                }
                link = response.url().clone();
                let mime = response
                    .headers()
                    .get("content-type")
                    .and_then(|v| v.to_str().ok())
                    .unwrap_or("")
                    .to_ascii_lowercase();
                let interval = response
                    .headers()
                    .get("icy-metaint")
                    .and_then(|h| h.to_str().ok())
                    .and_then(|s| s.parse::<usize>().ok())
                    .filter(|&n| n > 0);
                let path = link.path().to_ascii_lowercase();
                if path.ends_with(".pls") || path.ends_with(".m3u") || mime.contains("scpls") {
                    let mut list = String::new();
                    response
                        .by_ref()
                        .take(256 * 1024)
                        .read_to_string(&mut list)?;
                    if !list.contains("#EXT-X-") {
                        link = list
                            .lines()
                            .map(str::trim)
                            .filter(|s| !s.starts_with('#'))
                            .filter_map(|s| downloads::web(s.strip_prefix("File1=").unwrap_or(s)))
                            .next()
                            .ok_or_else(|| io::Error::other("Brak adresu w playliście."))?;
                    }
                } else if !path.ends_with(".m3u8")
                    && !path.ends_with(".mpd")
                    && !mime.contains("mpegurl")
                    && !mime.contains("dash+xml")
                    && mime != "application/sdp"
                {
                    if interval.is_some() {
                        let ext = if mime.contains("aac") {
                            "aac"
                        } else if mime.contains("ogg") {
                            "ogg"
                        } else {
                            "mp3"
                        };
                        let _ = events.send(Event::Format(ext));
                        record = None;
                    }
                    let (reader, writer) = std::io::pipe()?;
                    thread::spawn(move || {
                        let _ = relay(response, writer, interval, &events);
                    });
                    ff.stdin(reader)
                        .args(["-protocol_whitelist", "pipe", "-i", "pipe:0"]);
                    pipe = true;
                }
            }
            if !pipe {
                if login.is_some() {
                    return Err(io::Error::other(
                        "Nie można bezpiecznie przekazać hasła do segmentów playlisty.",
                    ));
                }
                if link.scheme() == "rtsp" {
                    ff.args(["-rtsp_transport", "tcp"]);
                }
                ff.args([
                    "-protocol_whitelist",
                    "http,https,tcp,tls,crypto,udp,rtp,rtsp,rtsps,rtmp,rtmps,srt",
                    "-i",
                    link.as_str(),
                ]);
            }
        }
    }
    AudioPipe::start(bass, ff, jobs, record, cancel)
}

fn listen(
    source: Source,
    events: mpsc::SyncSender<Event>,
    tx: Sender<Notice>,
    cancel: &AtomicBool,
    mute: &AtomicBool,
) -> io::Result<()> {
    let bass = unsafe { BassRuntime::load(BASS_DEVICE_DEFAULT)? };
    let (mut pipe, stream) = open(source, &bass, events, cancel)?;
    let set: BassChannelSetAttribute =
        unsafe { load_bass_symbol(&bass._library, b"BASS_ChannelSetAttribute\0")? };
    let _ = tx.send(Notice::Info("Odtwarzanie strumienia.".into()));
    let mut muted = false;
    while !cancel.load(Ordering::Acquire) {
        let delay = unsafe {
            let delay = pipe.pump(stream);
            if bass.is_stream_stopped(stream) {
                break;
            }
            let next = mute.load(Ordering::Acquire);
            if next != muted {
                set(stream, 2, if next { 0.0 } else { 1.0 });
                muted = next;
            }
            delay
        };
        thread::sleep(delay);
    }
    unsafe {
        bass.stop_stream(stream);
        bass.shutdown();
    }
    Ok(())
}

// A disabled control loses the focus and with it every key of the window.
unsafe fn disable_control(control: HWND, next: HWND) {
    if GetFocus() == control {
        SetFocus(next);
    }
    EnableWindow(control, 0);
}

const ACTION: u32 = WM_APP + 40;
const RECORD: usize = 101;
const MUTE: usize = 102;
const EXIT: usize = 103;

unsafe extern "system" fn window_proc(hwnd: HWND, msg: u32, wp: WPARAM, lp: LPARAM) -> LRESULT {
    match msg {
        WM_COMMAND if hiword(wp as u32) == 0 => {
            PostMessageW(hwnd, ACTION, loword(wp as u32) as usize, 0);
            0
        }
        WM_CLOSE => {
            PostMessageW(hwnd, ACTION, EXIT, 0);
            0
        }
        WM_DESTROY => {
            PostQuitMessage(0);
            0
        }
        WM_CTLCOLORSTATIC | WM_CTLCOLOREDIT => {
            SetTextColor(wp as HDC, 0x00ffff);
            SetBkColor(wp as HDC, 0);
            GetStockObject(4) as LRESULT
        }
        _ => DefWindowProcW(hwnd, msg, wp, lp),
    }
}

pub(super) fn run() -> io::Result<()> {
    let request: Request = serde_json::from_reader(io::stdin().take(128 * 1024))?;
    if !request.folder.is_absolute() || !request.folder.is_dir() {
        return Err(io::Error::other("Brak folderu do zapisu."));
    }
    let label = match &request.source {
        Source::Service(item) if downloads::web(&item.url).is_some() => item.title.clone(),
        Source::Direct { url, .. } => downloads::parsed_link(url)
            .and_then(|u| u.host_str().map(str::to_string))
            .unwrap_or_default(),
        _ => return Err(io::ErrorKind::InvalidInput.into()),
    };
    let nvda = NvdaController::new();
    let cancel = Arc::new(AtomicBool::new(false));
    let muted = Arc::new(AtomicBool::new(false));
    let (events, input) = mpsc::sync_channel(64);
    let (notices, updates) = mpsc::channel();
    let folder = request.folder;
    unsafe {
        let class = "AmigaFmStreamPlayer";
        SetCurrentProcessExplicitAppUserModelID(wide("pl.turek.AmigaFM.Stream").as_ptr());
        register_class(class, Some(window_proc)).map_err(io::Error::other)?;
        let hwnd = CreateWindowExW(
            WS_EX_APPWINDOW | WS_EX_CONTROLPARENT,
            wide(class).as_ptr(),
            wide(&format!("Strumień: {label} - Amiga FM")).as_ptr(),
            WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX,
            CW_USEDEFAULT,
            CW_USEDEFAULT,
            600,
            315,
            null_mut(),
            null_mut(),
            GetModuleHandleW(null()),
            null(),
        );
        if hwnd.is_null() {
            return Err(io::Error::last_os_error());
        }
        let control = |kind: &str,
                       text: &str,
                       style: u32,
                       id: usize,
                       x,
                       y,
                       width,
                       height|
         -> io::Result<HWND> {
            let c = CreateWindowExW(
                0,
                wide(kind).as_ptr(),
                wide(text).as_ptr(),
                WS_CHILD | WS_VISIBLE | style,
                x,
                y,
                width,
                height,
                hwnd,
                id as HMENU,
                GetModuleHandleW(null()),
                null(),
            );
            if c.is_null() {
                return Err(io::Error::last_os_error());
            }
            SendMessageW(c, WM_SETFONT, GetStockObject(17) as WPARAM, 1);
            Ok(c)
        };
        let status = control(
            "STATIC",
            "Łączenie ze strumieniem...",
            0,
            0,
            16,
            12,
            550,
            44,
        )?;
        control(
            "STATIC",
            "Czas nagrywania w sekundach lub gg:mm:ss (0 bez limitu):",
            0,
            0,
            16,
            60,
            430,
            23,
        )?;
        let time = control(
            "EDIT",
            "0",
            SINGLE_LINE_DIALOG_EDIT_STYLE | WS_BORDER,
            104,
            448,
            58,
            112,
            25,
        )?;
        let split = control(
            "BUTTON",
            "Nowy plik po zmianie tytułu audycji lub utworu (ICY)",
            WS_TABSTOP | BS_AUTOCHECKBOX as u32,
            105,
            16,
            90,
            548,
            28,
        )?;
        let record = control(
            "BUTTON",
            "Nagrywaj",
            WS_TABSTOP | BS_PUSHBUTTON as u32,
            RECORD,
            16,
            130,
            194,
            36,
        )?;
        let mute = control(
            "BUTTON",
            "Wycisz odsłuch",
            WS_TABSTOP | BS_AUTOCHECKBOX as u32,
            MUTE,
            220,
            130,
            190,
            36,
        )?;
        let close = control(
            "BUTTON",
            "Zamknij",
            WS_TABSTOP | BS_PUSHBUTTON as u32,
            EXIT,
            424,
            130,
            136,
            36,
        )?;
        control(
            "STATIC",
            &format!(
                "Folder: {}\r\nF1 odczytuje stan. Escape zamyka odtwarzacz.",
                folder.display()
            ),
            0,
            0,
            16,
            182,
            550,
            76,
        )?;
        ShowWindow(hwnd, SW_SHOW);
        SetFocus(record);
        if SetTimer(hwnd, 1, 140, None) == 0 {
            return Err(io::Error::last_os_error());
        }
        let feedback = notices.clone();
        let writer = thread::spawn(move || recorder(folder, label, input, feedback));
        if request.record {
            let _ = events.send(Event::Start(None, false));
        }
        let (stop, silent, out) = (cancel.clone(), muted.clone(), events.clone());
        thread::spawn(move || {
            let end = listen(request.source, out.clone(), notices.clone(), &stop, &silent);
            let _ = out.send(Event::Stop);
            let _ = out.send(Event::Close);
            let _ = notices.send(Notice::End(match end {
                Err(e) => format!("Błąd odtwarzania: {e}"),
                Ok(()) => "Strumień zakończony.".into(),
            }));
        });

        let mut recording = request.record;
        let mut ended = false;
        let mut msg: MSG = std::mem::zeroed();
        while GetMessageW(&mut msg, null_mut(), 0, 0) > 0 {
            if msg.message == WM_TIMER && msg.hwnd == hwnd {
                loop {
                    let notice = match updates.try_recv() {
                        Ok(notice) => notice,
                        Err(mpsc::TryRecvError::Empty) => break,
                        Err(mpsc::TryRecvError::Disconnected) => {
                            // The stream and the recorder have ended and nothing more can arrive.
                            KillTimer(hwnd, 1);
                            break;
                        }
                    };
                    let text = match notice {
                        Notice::Info(text) => text,
                        Notice::Recording(active, text) => {
                            recording = active;
                            SetWindowTextW(
                                record,
                                wide(if active {
                                    "Zatrzymaj nagrywanie"
                                } else {
                                    "Nagrywaj"
                                })
                                .as_ptr(),
                            );
                            for option in [time, split] {
                                if active {
                                    disable_control(option, if ended { close } else { record });
                                } else {
                                    EnableWindow(option, 1);
                                }
                            }
                            if ended {
                                continue;
                            }
                            text
                        }
                        Notice::End(text) => {
                            ended = true;
                            disable_control(record, close);
                            disable_control(mute, close);
                            text
                        }
                    };
                    SetWindowTextW(status, wide(&text).as_ptr());
                    nvda.speak_non_interrupting(&text);
                }
                continue;
            }
            if msg.message == ACTION {
                match msg.wParam {
                    EXIT | 2 => break,
                    RECORD if !ended => {
                        let cmd = if recording {
                            Event::Stop
                        } else {
                            let Some(d) = duration(&read_window_text(time)) else {
                                nvda.speak("Podaj liczbę sekund albo czas godziny, minuty i sekundy. Maksymalnie siedem dni.");
                                SetFocus(time);
                                continue;
                            };
                            Event::Start(d, is_button_checked(split))
                        };
                        if events.try_send(cmd).is_ok() {
                            recording = !recording;
                        } else {
                            nvda.speak("Zapis jest zajęty. Spróbuj ponownie.");
                        }
                    }
                    MUTE => muted.store(is_button_checked(mute), Ordering::Release),
                    _ => (),
                }
                continue;
            }
            if msg.message == WM_KEYDOWN {
                match msg.wParam as u16 {
                    VK_ESCAPE => break,
                    VK_RETURN => {
                        if !is_repeated_dialog_action(&msg) {
                            let target = if GetFocus() == time {
                                record
                            } else {
                                GetFocus()
                            };
                            SendMessageW(target, 0x00F5, 0, 0);
                        }
                        continue;
                    }
                    0x70 => {
                        nvda.speak(&format!(
                            "{} {}",
                            read_window_text(status),
                            if recording {
                                "Nagrywanie włączone."
                            } else {
                                "Nagrywanie wyłączone."
                            }
                        ));
                        continue;
                    }
                    0x41 if ctrl_pressed() && GetFocus() == time => {
                        SendMessageW(time, EM_SETSEL, 0, -1);
                        continue;
                    }
                    _ => (),
                }
            }
            if IsDialogMessageW(hwnd, &msg) == 0 {
                TranslateMessage(&msg);
                DispatchMessageW(&msg);
            }
        }
        cancel.store(true, Ordering::Release);
        let _ = events.send(Event::Close);
        let _ = writer.join();
        KillTimer(hwnd, 1);
        DestroyWindow(hwnd);
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn disabling_the_focused_control_moves_the_focus() {
        unsafe {
            let control = |class: &str, style, parent| CreateWindowExW(
                0, wide(class).as_ptr(), null(), style, 0, 0, 80, 40,
                parent, null_mut(), GetModuleHandleW(null()), null(),
            );
            let window = control("STATIC", WS_CAPTION, null_mut());
            let [record, close] = [(); 2].map(|_| control("BUTTON", WS_CHILD | WS_VISIBLE, window));
            SetFocus(record);
            assert_eq!(GetFocus(), record);
            disable_control(record, close);
            assert_eq!(GetFocus(), close);
            disable_control(record, record);
            assert_eq!(GetFocus(), close);
            DestroyWindow(window);
        }
    }
    #[test]
    #[ignore = "Uses local live HLS fixture, FFmpeg and BASS"]
    fn hls_decode_and_record() {
        let url = std::env::var("AMIGAFM_LOCAL_HLS_FIXTURE").unwrap();
        assert_eq!(downloads::web(&url).unwrap().host_str(), Some("127.0.0.1"));
        let (events, input) = mpsc::sync_channel(64);
        let (feedback, _) = mpsc::channel();
        let temp = tempfile::tempdir().unwrap();
        let folder = temp.path().to_owned();
        let writer = thread::spawn(move || recorder(folder, "test".into(), input, feedback));
        events
            .send(Event::Start(Some(Duration::from_secs(2)), false))
            .unwrap();
        let bass = unsafe { BassRuntime::load(BASS_DEVICE_NO_SOUND).unwrap() };
        let (mut pipe, stream) = open(
            Source::Direct { url, login: None },
            &bass,
            events.clone(),
            &AtomicBool::new(false),
        )
        .unwrap();
        for _ in 0..15 {
            unsafe {
                pipe.pump(stream);
            }
            thread::sleep(Duration::from_millis(100));
        }
        drop(pipe);
        unsafe {
            bass.stop_stream(stream);
            bass.shutdown();
        }
        events.send(Event::Close).unwrap();
        writer.join().unwrap();
        let path = fs::read_dir(temp.path())
            .unwrap()
            .next()
            .unwrap()
            .unwrap()
            .path();
        let bytes = fs::read(&path).unwrap();
        assert!(bytes.len() > 188);
        assert!(bytes.chunks(188).all(|p| p[0] == 0x47));
    }

    #[test]
    #[ignore = "Uses a local ICY MP3 fixture, BASS and FFmpeg"]
    fn icy_recording_with_real_metadata() {
        let url = std::env::var("AMIGAFM_LOCAL_ICY_FIXTURE").unwrap();
        assert_eq!(downloads::web(&url).unwrap().host_str(), Some("127.0.0.1"));
        let (events, input) = mpsc::sync_channel(64);
        let (feedback, _) = mpsc::channel();
        let temp = tempfile::tempdir().unwrap();
        let folder = temp.path().to_owned();
        let writer = thread::spawn(move || recorder(folder, "Radio".into(), input, feedback));
        events.send(Event::Start(None, true)).unwrap();
        let bass = unsafe { BassRuntime::load(BASS_DEVICE_NO_SOUND).unwrap() };
        let (mut pipe, stream) = open(
            Source::Direct { url, login: None },
            &bass,
            events.clone(),
            &AtomicBool::new(false),
        )
        .unwrap();
        let deadline = Instant::now() + Duration::from_secs(12);
        while Instant::now() < deadline && fs::read_dir(temp.path()).unwrap().count() < 3 {
            unsafe {
                pipe.pump(stream);
            }
            thread::sleep(Duration::from_millis(100));
        }
        drop(pipe);
        unsafe {
            bass.stop_stream(stream);
            bass.shutdown();
        }
        events.send(Event::Close).unwrap();
        writer.join().unwrap();
        let files = fs::read_dir(temp.path())
            .unwrap()
            .map(|f| f.unwrap().path())
            .collect::<Vec<_>>();
        assert_eq!(files.len(), 3);
        assert!(files.iter().all(
            |p| p.extension() == Some(OsStr::new("mp3")) && fs::metadata(p).unwrap().len() > 0
        ));
    }

    #[test]
    fn playback_sleeps_longer_only_with_enough_queued_sound() {
        assert_eq!(pump_delay(0), Duration::from_millis(25));
        assert_eq!(pump_delay(48_000), Duration::from_millis(62));
        assert_eq!(pump_delay(96_000), Duration::from_millis(100));
        assert_eq!(pump_delay(u32::MAX), Duration::from_millis(100));
    }

    #[test]
    fn recording_limit_ends_without_more_data_and_close_releases_the_notices() {
        let temp = tempfile::tempdir().unwrap();
        let folder = temp.path().to_owned();
        let (tx, rx) = mpsc::sync_channel(8);
        let (status, notices) = mpsc::channel();
        let writer = thread::spawn(move || recorder(folder, "Radio".into(), rx, status));
        tx.send(Event::Format("mp3")).unwrap();
        tx.send(Event::Start(Some(Duration::from_millis(150)), false)).unwrap();
        tx.send(Event::Data(b"abc".to_vec())).unwrap();
        let mut active = Vec::new();
        for _ in 0..3 {
            let Ok(Notice::Recording(on, _)) = notices.recv_timeout(Duration::from_secs(10)) else {
                panic!("missing recording notice");
            };
            active.push(on);
        }
        assert_eq!(active, [true, true, false]);
        tx.send(Event::Stop).unwrap();
        tx.send(Event::Close).unwrap();
        writer.join().unwrap();
        assert!(matches!(notices.try_recv(), Err(mpsc::TryRecvError::Disconnected)));
    }

    #[test]
    fn duration_accepts_seconds_and_clocks_but_rejects_malformed_times() {
        assert_eq!(duration("0"), Some(None));
        assert_eq!(duration("01:02:03"), duration("3723"));
        assert_eq!(duration("02:10"), duration("130"));
        for bad in [
            "-3",
            "",
            "2:60",
            "77:66:11",
            "18446744073709551615",
            "1:2:3:4",
        ] {
            assert_eq!(duration(bad), None);
        }
    }

    #[test]
    fn radio_demux_and_recording_split_only_when_the_title_changes() {
        let temp = tempfile::tempdir().unwrap();
        let (tx, rx) = mpsc::sync_channel(32);
        let (status, _) = mpsc::channel();
        tx.send(Event::Format("mp3")).unwrap();
        tx.send(Event::Start(None, true)).unwrap();
        let mut bytes = Vec::new();
        for (samples, title) in [("abc", "A"), ("def", "A"), ("ghi", "B")] {
            bytes.extend_from_slice(samples.as_bytes());
            bytes.push(1);
            bytes.extend_from_slice(format!("StreamTitle='{title}';").as_bytes());
        }
        bytes.extend_from_slice(b"jk");
        let mut audio = Vec::new();
        relay(bytes.as_slice(), &mut audio, Some(3), &tx).unwrap();
        assert_eq!(audio, b"abcdefghijk");
        tx.send(Event::Close).unwrap();
        recorder(temp.path().to_owned(), "Radio".into(), rx, status);
        let mut saved = fs::read_dir(temp.path())
            .unwrap()
            .map(|f| fs::read(f.unwrap().path()).unwrap())
            .collect::<Vec<_>>();
        saved.sort();
        assert_eq!(
            saved,
            vec![b"abc".to_vec(), b"defghi".to_vec(), b"jk".to_vec()]
        );
    }
}

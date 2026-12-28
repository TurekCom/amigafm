use super::*;
use reqwest::blocking::Response;
use reqwest::header::{CONTENT_DISPOSITION, CONTENT_TYPE};
use std::os::windows::fs::OpenOptionsExt;
use std::os::windows::io::{AsRawHandle, OwnedHandle};
use std::process::Child;
use windows_sys::Win32::System::JobObjects::AssignProcessToJobObject;

#[derive(Clone, Debug, PartialEq, Eq)]
pub(super) struct Results {
    pub origin: PanelLocation,
    selected: Option<PathBuf>,
    pub items: Vec<Item>,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
pub(super) struct Item {
    pub url: String,
    pub title: String,
    playlist_index: Option<u64>,
    live: bool,
}

impl Item {
    pub(super) fn select(&self, command: &mut Command) {
        if let Some(index) = self.playlist_index {
            command.arg("--playlist-items").arg(index.to_string());
        } else {
            command.arg("--no-playlist");
        }
        command.arg("--").arg(&self.url);
    }
}

impl Results {
    pub fn entries(&self) -> Vec<PanelEntry> {
        if self.items.is_empty() {
            return vec![PanelEntry::search_empty()];
        }
        self.items
            .iter()
            .enumerate()
            .map(|(i, item)| PanelEntry {
                name: if item.live {
                    format!("{}, na żywo", item.title)
                } else {
                    item.title.clone()
                },
                kind: EntryKind::File,
                // A stable mark, never a real path and never the service URL.
                path: Some(PathBuf::from(format!("<media:{i}>"))),
                type_label: Some("multimedia".into()),
                ..PanelEntry::search_empty()
            })
            .collect()
    }

    pub fn find(&self, key: &Path) -> Option<&Item> {
        let i = key
            .to_str()?
            .strip_prefix("<media:")?
            .strip_suffix('>')?
            .parse::<usize>()
            .ok()?;
        self.items.get(i)
    }

    pub fn back(&self) -> panel_navigation::Visit {
        panel_navigation::Visit::to_location(
            self.origin.clone(),
            self.selected.clone().map(panel_navigation::Position::Path),
        )
    }
}

pub(super) fn unavailable(
    panel: &PanelModel,
    other: &PanelModel,
    action: PanelAction,
) -> Option<&'static str> {
    use PanelAction::*;
    match action {
        Copy if !command_context::writable_directory(&other.location)
            && !other.partition_writable() =>
        {
            Some("Otwórz folder docelowy w drugim panelu.")
        }
        FilePreview | MediaPreview | Open | Copy | ToggleMark
            if !panel.selected_entry().is_some_and(PanelEntry::is_markable) =>
        {
            Some("Wybierz nagranie.")
        }
        Copy | FilePreview | MediaPreview | Open | Up | ExitSearch | ToggleMark
        | ExtendSelection(_) | ExtendToEdge(_) | MarkAll | UnmarkAll | InvertMarks | MarkByName
        | JumpMarked(_) | SwitchPanel | SelectFirst | SelectLast | SelectPage(_) | ContextMenu
        | Filter | ClearPanelFilter | CommandPalette | ShortcutList | ToggleKeyboardHelp
        | Preferences | GoToPath | GoToDownloads | GoToDocuments | GoToProfile | DrivePicker(_)
        | HistoryBack | HistoryForward | CheckUpdate | BackgroundAudio(_) | Refresh => None,
        _ => Some(
            "W wynikach multimediów użyj F3 do podglądu, F5 do pobrania lub Escape, żeby wrócić.",
        ),
    }
}

pub(super) fn parsed_link(text: &str) -> Option<Url> {
    let value = text.trim();
    if value.len() > 16384 || value.chars().any(char::is_control) {
        return None;
    }
    let url = Url::parse(value).ok()?;
    (matches!(
        url.scheme(),
        "http" | "https" | "rtp" | "rtsp" | "rtsps" | "rtmp" | "rtmps" | "udp" | "srt"
    ) && url.has_host()
        && url.username().is_empty()
        && url.password().is_none())
    .then_some(url)
}

pub(super) fn web(text: &str) -> Option<Url> {
    parsed_link(text).filter(|url| matches!(url.scheme(), "http" | "https"))
}

fn query(text: &str) -> io::Result<String> {
    let value = text.trim();
    if let Some(url) = web(value) {
        return Ok(url.into());
    }
    if value.is_empty() || value.contains("://") || value.chars().any(char::is_control) {
        return Err(io::Error::other(
            "Wklej adres HTTP lub HTTPS bez hasła albo wpisz szukaną frazę.",
        ));
    }
    for prefix in ["ytsearch", "scsearch", "ytsearchdate", "yvsearch"] {
        if let Some(words) = value.strip_prefix(prefix).and_then(|s| s.strip_prefix(':')) {
            return Ok(format!("{prefix}30:{words}"));
        }
    }
    Ok(format!("ytsearch30:{value}"))
}

fn parse_item(line: &str) -> Option<Item> {
    let v: serde_json::Value = serde_json::from_str(line).ok()?;
    let link = ["webpage_url", "url", "original_url"]
        .into_iter()
        .find_map(|k| v[k].as_str().and_then(web))?;
    let title = v["title"]
        .as_str()
        .or_else(|| v["id"].as_str())
        .unwrap_or("Nagranie")
        .split_whitespace()
        .collect::<Vec<_>>()
        .join(" ")
        .chars()
        .take(350)
        .collect();
    // Generic extractors can share one webpage between several embedded media.
    // Re-resolve the selected item rather than storing a short-lived CDN address.
    let playlist_index = v["playlist_webpage_url"]
        .as_str()
        .and_then(web)
        .filter(|playlist| *playlist == link)
        .and_then(|_| v["playlist_index"].as_u64())
        .filter(|&n| n > 0);
    Some(Item {
        title,
        url: link.into(),
        playlist_index,
        live: v["is_live"] == true || v["live_status"] == "is_live",
    })
}

pub(super) fn spawn(cmd: &mut Command) -> io::Result<(Child, OwnedHandle)> {
    let job = worker_process::limit_job(2048 * 1024 * 1024)?;
    let mut child = cmd.creation_flags(CREATE_NO_WINDOW_FLAG).spawn()?;
    if unsafe { AssignProcessToJobObject(job.as_raw_handle(), child.as_raw_handle()) } == 0 {
        let err = io::Error::last_os_error();
        let _ = child.kill();
        let _ = child.wait();
        return Err(err);
    }
    Ok((child, job))
}

pub(super) fn ffmpeg() -> io::Result<PathBuf> {
    // A separate stream player has no other source when only the downloaded pair exists.
    let _ = media_update::verified_ffmpeg_directory();
    audio_conversion::Engine::discover()
        .map(|e| e.ffmpeg())
        .ok_or_else(|| io::Error::other("Brak FFmpeg. Zaktualizuj narzędzia multimedialne."))
}

// yt-dlp unpacks itself into TEMP and cannot clean up when its job is closed.
// Give each run its own directory and remove those left by finished runs.
// The lock is the standard input of yt-dlp, so it stays locked at least as long as yt-dlp runs.
pub(super) const SCRATCH: &str = "AmigaFmYtDlp";

fn scratch(root: &Path) -> io::Result<(PathBuf, fs::File)> {
    fs::create_dir_all(root)?;
    let dir = tempfile::Builder::new()
        .prefix("yt-")
        .tempdir_in(root)?
        .keep();
    let lock = fs::OpenOptions::new()
        .read(true)
        .write(true)
        .create_new(true)
        .share_mode(0)
        .open(dir.join("lock"))?;
    let root = root.to_owned();
    thread::spawn(move || remove_finished_scratch(&root));
    Ok((dir, lock))
}

pub(super) fn remove_finished_scratch(root: &Path) {
    for entry in temp_cleanup::entries(root) {
        if !entry.file_name().to_string_lossy().starts_with("yt-") {
            continue;
        }
        let path = entry.path();
        // The lock cannot be opened while either process of yt-dlp is running.
        // Its ffmpeg does not hold the lock, but does not use this directory.
        let finished = match fs::File::open(path.join("lock")) {
            Ok(_) => true,
            // A new directory without a lock yet, or one not fully removed before.
            Err(error) if error.kind() == io::ErrorKind::NotFound => fs::metadata(&path)
                .and_then(|m| m.modified())
                .is_ok_and(|t| t.elapsed().is_ok_and(|age| age > Duration::from_secs(3600))),
            Err(_) => false,
        };
        if finished {
            let _ = fs::remove_dir_all(path);
        }
    }
}

pub(super) fn yt_command() -> io::Result<(Command, fs::File)> {
    let (path, file) = media_update::downloader()?;
    let (scratch, lock) = scratch(&std::env::temp_dir().join(SCRATCH)).map_err(|error| {
        io::Error::other(format!(
            "Nie można przygotować folderu tymczasowego dla yt-dlp. Sprawdź wolne miejsce i dostęp do folderu TEMP. {error}"
        ))
    })?;
    let mut cmd = Command::new(&path);
    cmd.current_dir(path.parent().unwrap())
        .envs([("TEMP", &scratch), ("TMP", &scratch)])
        .args([
            "--ignore-config",
            "--no-plugin-dirs",
            "--no-cache-dir",
            "--no-colors",
            "--encoding",
            "utf-8",
            "--socket-timeout",
            "15",
            "--retries",
            "2",
            "--extractor-retries",
            "1",
            "--no-warnings",
        ])
        .stdin(lock)
        .stdout(Stdio::piped())
        .stderr(Stdio::null());
    if let Ok(ffmpeg) = ffmpeg() {
        cmd.arg("--ffmpeg-location").arg(ffmpeg);
    }
    if let Some(root) = std::env::var_os("ProgramFiles") {
        let node = PathBuf::from(root).join("nodejs/node.exe");
        if node.is_file() {
            cmd.arg("--js-runtimes")
                .arg(format!("node:{}", node.display()));
        }
    }
    Ok((cmd, file))
}

fn canceled(flag: &AtomicBool) -> io::Result<()> {
    if flag.load(Ordering::Acquire) {
        Err(io::ErrorKind::Interrupted.into())
    } else {
        Ok(())
    }
}

// Drain stdout concurrently. A blocked extractor must not block Escape or leave its ffmpeg children.
fn run_yt(
    cmd: &mut Command,
    cancel: &AtomicBool,
    mut line: impl FnMut(&str) -> io::Result<()>,
) -> io::Result<()> {
    canceled(cancel)?;
    let (mut child, _job) = spawn(cmd.stderr(Stdio::piped()))?;
    let stdout = child.stdout.take().unwrap();
    let stderr = child.stderr.take().unwrap();
    let (reasons, reason) = mpsc::channel();
    thread::spawn(move || {
        let mut errors = Vec::new();
        for line in BufReader::new(stderr).split(b'\n').map_while(Result::ok) {
            errors.extend(line);
            // The end tells why the program gave up.
            errors.drain(..errors.len().saturating_sub(16 * 1024));
        }
        let _ = reasons.send(String::from_utf8_lossy(&errors).into_owned());
    });
    let (tx, rx) = mpsc::sync_channel(32);
    thread::spawn(move || {
        let mut reader = BufReader::new(stdout);
        loop {
            let mut buf = vec![];
            match reader.by_ref().take(256 * 1024).read_until(b'\n', &mut buf) {
                Ok(0) | Err(_) => break,
                Ok(_) if buf.len() >= 256 * 1024 => break,
                Ok(_) => {
                    if tx.send(buf).is_err() {
                        break;
                    }
                }
            }
        }
    });
    loop {
        canceled(cancel)?;
        match rx.recv_timeout(Duration::from_millis(100)) {
            Ok(bytes) => line(String::from_utf8_lossy(&bytes).trim())?,
            Err(mpsc::RecvTimeoutError::Disconnected) => {
                if let Some(status) = child.try_wait()? {
                    return if status.success() {
                        Ok(())
                    } else {
                        Err(yt_error(&reason.recv_timeout(Duration::from_secs(1)).unwrap_or_default()))
                    };
                }
                thread::sleep(Duration::from_millis(40));
            }
            Err(mpsc::RecvTimeoutError::Timeout) => (),
        }
    }
}

// Only the reasons that make further downloads pointless are told apart.
fn yt_error(reason: &str) -> io::Error {
    let reason = reason.to_ascii_lowercase();
    let says = |texts: &[&str]| texts.iter().any(|text| reason.contains(text));
    if says(&["no space left on device", "[errno 28]", "not enough space on the disk", "winerror 112]"]) {
        return io::Error::new(io::ErrorKind::StorageFull, "Brak miejsca na dysku.");
    }
    if says(&["getaddrinfo failed", "failed to resolve", "network is unreachable", "failed to establish a new connection",
        "winerror 10051", "winerror 10060", "winerror 10061", "winerror 10065", "connection timed out", "read timed out"])
    {
        return io::Error::new(io::ErrorKind::NotConnected, "Brak połączenia z serwisem.");
    }
    io::Error::other("yt-dlp nie może odczytać materiału. Sprawdź adres, dostęp do serwisu i aktualizacje narzędzi.")
}

fn lookup(query: &str, cancel: &AtomicBool) -> io::Result<Vec<Item>> {
    let (mut cmd, _guard) = yt_command()?;
    cmd.args([
        "--flat-playlist",
        "--skip-download",
        "--print",
        "%(.{title,id,webpage_url,url,original_url,is_live,live_status,playlist_index,playlist_webpage_url})j",
        "--",
        query,
    ]);
    let mut items = Vec::new();
    let mut seen = HashSet::new();
    let result = run_yt(&mut cmd, cancel, |line| {
        if let Some(item) = parse_item(line)
            && seen.insert((item.url.clone(), item.playlist_index))
        {
            items.push(item);
        }
        Ok(())
    });
    canceled(cancel)?;
    if items.is_empty() {
        result?;
    }
    Ok(items)
}

fn stream_response(r: &Response) -> bool {
    let mime = r
        .headers()
        .get(CONTENT_TYPE)
        .and_then(|v| v.to_str().ok())
        .unwrap_or("")
        .split(';')
        .next()
        .unwrap_or("")
        .trim()
        .to_ascii_lowercase();
    let path = r.url().path().to_ascii_lowercase();
    matches!(
        mime.as_str(),
        "application/vnd.apple.mpegurl"
            | "application/x-mpegurl"
            | "audio/mpegurl"
            | "audio/x-mpegurl"
            | "application/dash+xml"
            | "application/sdp"
            | "audio/x-scpls"
    ) || [".m3u8", ".mpd", ".m3u", ".pls"]
        .iter()
        .any(|e| path.ends_with(e))
        || r.headers().keys().any(|k| k.as_str().starts_with("icy-"))
        || (r.content_length().is_none()
            && !r.headers().contains_key(CONTENT_DISPOSITION)
            && (mime.starts_with("audio/") || mime.starts_with("video/")))
}

pub(super) fn request(
    url: Url,
    auth: Option<&(String, String)>,
    icy: bool,
) -> io::Result<Response> {
    let client = reqwest::blocking::Client::builder()
        .user_agent("AmigaFM/0.6")
        .connect_timeout(Duration::from_secs(12))
        .redirect(reqwest::redirect::Policy::none())
        .build()
        .map_err(io::Error::other)?;
    let mut current = url.clone();
    for _ in 0..10 {
        let mut req = client.get(current.clone());
        if icy {
            req = req.header("Icy-MetaData", "1");
        }
        if let Some((user, password)) = auth
            && url.origin() == current.origin()
        {
            req = req.basic_auth(user, Some(password));
        }
        let response = req.send().map_err(|e| io::Error::other(e.without_url()))?;
        if !response.status().is_redirection() {
            return Ok(response);
        }
        let next = response
            .headers()
            .get("location")
            .and_then(|v| v.to_str().ok())
            .and_then(|v| current.join(v).ok())
            .and_then(|u| web(u.as_str()))
            .ok_or_else(|| io::Error::other("Nieprawidłowe przekierowanie."))?;
        if current.scheme() == "https" && next.scheme() == "http" {
            return Err(io::Error::other(
                "Odrzucono przekierowanie z HTTPS do HTTP.",
            ));
        }
        current = next;
    }
    Err(io::Error::other("Za dużo przekierowań."))
}

pub(super) fn safe_name(raw: &str) -> String {
    let name: String = raw
        .chars()
        .take(140)
        .map(|c| {
            if c.is_control() || "<>:\"/\\|?*".contains(c) {
                '_'
            } else {
                c
            }
        })
        .collect();
    let name = name.trim().trim_end_matches(['.', ' ']);
    if file_apps::validate_filename(name).is_err() {
        return "pobrany-plik".into();
    }
    name.into()
}

fn download_name(url: &Url, disposition: &str) -> String {
    let mut name = None;
    for field in disposition.split(';').skip(1) {
        let Some((key, value)) = field.trim().split_once('=') else {
            continue;
        };
        let value = value.trim().trim_matches('"');
        if key.eq_ignore_ascii_case("filename*")
            && let Some((_, data)) = value.split_once("''")
        {
            name = Some(percent_decode_lossy(data));
            break;
        }
        if key.eq_ignore_ascii_case("filename") {
            name = Some(value.to_owned());
        }
    }
    let fallback = url
        .path_segments()
        .and_then(|mut s| s.next_back())
        .unwrap_or("");
    safe_name(&name.unwrap_or_else(|| percent_decode_lossy(fallback)))
}

// A page address usually means a mistaken command: the recording is behind the page.
fn unexpected_page(url: &Url, response: &Response) -> bool {
    let header = |name| {
        response.headers().get(name).and_then(|v| v.to_str().ok()).unwrap_or("").trim().to_ascii_lowercase()
    };
    let kind = header(CONTENT_TYPE);
    let disposition = header(CONTENT_DISPOSITION);
    let path = url.path().to_ascii_lowercase();
    matches!(kind.split(';').next().unwrap_or("").trim(), "text/html" | "application/xhtml+xml")
        && !disposition.starts_with("attachment")
        && !disposition.contains("filename")
        && ![".html", ".htm", ".xhtml"].iter().any(|ext| path.ends_with(ext))
}

#[derive(Default)]
struct Batch {
    saved: Vec<PathBuf>,
    failed: Vec<(String, String)>,
    untried: usize,
    // Why the rest was not tried.
    stopped: Option<&'static str>,
    canceled: bool,
}

impl Batch {
    fn total(&self) -> usize {
        self.saved.len() + self.failed.len() + self.untried
    }

    // The first line is spoken, the rest gives the reasons.
    fn report(&self, sent_later: bool) -> Vec<String> {
        let (saved, total) = (self.saved.len(), self.total());
        if self.canceled {
            let mut summary = match (saved, sent_later) {
                (0, _) => "Anulowano pobieranie.".into(),
                (_, true) => "Anulowano pobieranie. Do folderu docelowego nic nie wysłano.".into(),
                _ => format!("Anulowano pobieranie. Wcześniej zapisano {saved} z {total}."),
            };
            if !self.failed.is_empty() {
                summary.push_str(&format!(" Nie udało się: {}.", self.names()));
            }
            return self.with_reasons(summary);
        }
        if self.failed.is_empty() {
            return vec![format!("Pobieranie ukończone. Liczba plików: {total}.")];
        }
        if let ([(name, reason)], 1) = (self.failed.as_slice(), total) {
            return vec![format!("Błąd pobierania: {name}: {reason}")];
        }
        let mut summary = format!("Pobrano {saved} z {total}. Nie udało się: {}.", self.names());
        if let Some(reason) = self.stopped.filter(|_| self.untried > 0) {
            summary.push_str(&format!(" Przerwano z powodu {reason}. Nie próbowano pobrać: {}.", self.untried));
        }
        self.with_reasons(summary)
    }

    fn names(&self) -> String {
        let mut names = self.failed.iter().take(5).map(|(name, _)| name.as_str()).collect::<Vec<_>>().join("; ");
        let more = self.failed.len().saturating_sub(5);
        if more > 0 {
            names.push_str(&format!("; i jeszcze {more}"));
        }
        names
    }

    fn with_reasons(&self, summary: String) -> Vec<String> {
        let mut lines = vec![summary];
        lines.extend(self.failed.iter().map(|(name, reason)| format!("{name}: {reason}")));
        lines
    }
}

fn save_all(
    files: Vec<Download>,
    folder: &Path,
    cancel: &AtomicBool,
    mut progress: impl FnMut(usize, &str, String, Option<u8>),
) -> Batch {
    let mut batch = Batch { untried: files.len(), ..Batch::default() };
    let mut without_connection = 0;
    for (i, file) in files.into_iter().enumerate() {
        if cancel.load(Ordering::Acquire) {
            batch.canceled = true;
            break;
        }
        let title = file.title().to_string();
        progress(i, &title, "Łączenie z serwerem".into(), None);
        match file.save(folder, cancel, |status, percent| progress(i, &title, status, percent)) {
            Ok(path) => {
                without_connection = 0;
                batch.saved.push(path);
            }
            Err(_) if cancel.load(Ordering::Acquire) => {
                batch.canceled = true;
                break;
            }
            Err(e) => {
                without_connection = if e.kind() == io::ErrorKind::NotConnected { without_connection + 1 } else { 0 };
                batch.stopped = match e.kind() {
                    io::ErrorKind::StorageFull | io::ErrorKind::QuotaExceeded => Some("braku miejsca na dysku"),
                    // One recording can be out of reach on its own, three in a row mean a lost network.
                    _ if without_connection == 3 => Some("braku połączenia"),
                    _ => None,
                };
                batch.failed.push((title, e.to_string()));
                if batch.stopped.is_some() {
                    batch.untried -= 1;
                    break;
                }
            }
        }
        batch.untried -= 1;
    }
    batch
}

fn publish(path: &Path, folder: &Path, name: &str) -> io::Result<PathBuf> {
    file_apps::validate_filename(name).map_err(io::Error::other)?;
    let source = Path::new(name);
    let stem = source.file_stem().unwrap_or_default().to_string_lossy();
    let ext = source
        .extension()
        .map_or(String::new(), |s| format!(".{}", s.to_string_lossy()));
    let mut zone = path.as_os_str().to_owned();
    zone.push(":Zone.Identifier");
    // Disks without NTFS alternate streams cannot store Mark of the Web.
    if let Err(e) = fs::write(zone, b"[ZoneTransfer]\r\nZoneId=3\r\n") {
        if !matches!(e.raw_os_error(), Some(1 | 50 | 87 | 123)) {
            return Err(e);
        }
    }
    for i in 0..10000 {
        let target = folder.join(if i == 0 {
            name.to_string()
        } else {
            format!("{stem} ({i}){ext}")
        });
        match transfer_io::rename_new(path, &target) {
            Ok(()) => return Ok(target),
            Err(e) if e.kind() == io::ErrorKind::AlreadyExists => (),
            Err(e) => return Err(e),
        }
    }
    Err(io::Error::other("Brak wolnej nazwy pliku."))
}

enum Download {
    File(Response, String),
    Media(Item),
}

impl Download {
    fn title(&self) -> &str {
        match self {
            Self::File(_, name) => name,
            Self::Media(item) => &item.title,
        }
    }

    fn save(
        self,
        folder: &Path,
        cancel: &AtomicBool,
        mut progress: impl FnMut(String, Option<u8>),
    ) -> io::Result<PathBuf> {
        let stage = tempfile::Builder::new()
            .prefix(".amigafm-")
            .tempdir_in(folder)?;
        let (source, name) = match self {
            Self::File(mut response, name) => {
                let total = response.content_length();
                let mut done = 0u64;
                let path = stage.path().join("download.part");
                let mut file = fs::File::create_new(&path)?;
                let mut buffer = vec![0; 128 * 1024];
                let mut last = None::<Instant>;
                loop {
                    canceled(cancel)?;
                    let n = response.read(&mut buffer)?;
                    if n == 0 {
                        break;
                    }
                    file.write_all(&buffer[..n])?;
                    done += n as u64;
                    if last.is_none_or(|t| t.elapsed() >= Duration::from_millis(180)) {
                        last = Some(Instant::now());
                        let bytes = format_bytes(done);
                        match total.filter(|&n| n > 0) {
                            Some(size) => {
                                let p = (done.saturating_mul(100) / size).min(100) as u8;
                                progress(
                                    format!("{p}%, {bytes} z {}", format_bytes(size)),
                                    Some(p),
                                );
                            }
                            None => progress(bytes, None),
                        }
                    }
                }
                if total.is_some_and(|size| size != done) {
                    return Err(io::ErrorKind::UnexpectedEof.into());
                }
                file.sync_all()?;
                (path, name)
            }
            Self::Media(item) => {
                let (mut cmd, _guard) = yt_command()?;
                cmd.args([
                    "--windows-filenames",
                    "--no-overwrites",
                    "--newline",
                    "--progress",
                    "--progress-template",
                    "download:%(progress._percent_str)s, %(progress._downloaded_bytes_str)s",
                    "--print",
                    "after_move:done",
                    "--no-simulate",
                    "--paths",
                ])
                .arg(stage.path())
                .args(["-o", "media.%(ext)s"]);
                item.select(&mut cmd);
                run_yt(&mut cmd, cancel, |line| {
                    let p = line
                        .split_once('%')
                        .and_then(|(p, _)| p.trim().parse::<f32>().ok())
                        .map(|n| n.clamp(0., 100.) as u8);
                    if p.is_some() {
                        progress(line.into(), p);
                    }
                    Ok(())
                })?;
                let mut files = fs::read_dir(stage.path())?;
                let file = files
                    .next()
                    .transpose()?
                    .ok_or_else(|| io::Error::other("Brak pobranego pliku."))?;
                let path = file.path();
                if files.next().is_some()
                    || !file.file_type()?.is_file()
                    || file.metadata()?.len() == 0
                    || path.file_stem() != Some(OsStr::new("media"))
                {
                    return Err(io::Error::other(
                        "Nie udało się dokończyć pobierania multimediów.",
                    ));
                }
                let ext = path.extension().and_then(OsStr::to_str).unwrap_or("bin");
                (path.clone(), format!("{}.{ext}", safe_name(&item.title)))
            }
        };
        canceled(cancel)?;
        publish(&source, folder, &name)
    }
}

impl AppState {
    unsafe fn link_input(&self, media: bool) -> Option<String> {
        let initial = clipboard_files::text(self.hwnd)
            .filter(|s| {
                if media {
                    web(s).is_some()
                } else {
                    parsed_link(s).is_some()
                }
            })
            .unwrap_or_default();
        let labels = if media {
            InputDialogLabels {
                title: "Pobierz multimedia",
                field: "Link lub fraza:",
                instructions: Some(
                    "Wklej adres nagrania lub playlisty albo wpisz frazę. Domyślnie YouTube. Dla SoundCloud wpisz scsearch: przed frazą.",
                ),
                accept: "&Szukaj",
                cancel: "Anuluj",
            }
        } else {
            InputDialogLabels {
                title: "Pobierz z linku",
                field: "Adres:",
                instructions: Some(
                    "Wklej link do pliku lub strumienia. Link ze schowka można zastąpić.",
                ),
                accept: "&Pobierz",
                cancel: "Anuluj",
            }
        };
        show_input_dialog_with_labels(self.hwnd, labels, initial.trim(), Some(&self.nvda))
    }

    unsafe fn login(&self, url: &Url, retry: bool) -> Option<(String, String)> {
        let mut prompt = format!(
            "Serwer {} wymaga logowania.",
            url.origin().ascii_serialization()
        );
        if retry {
            prompt.push_str(" Dane zostały odrzucone.");
        }
        if url.scheme() == "http" {
            prompt.push_str(" Uwaga: HTTP przesyła hasło bez szyfrowania.");
        }
        let name = show_input_dialog_with_labels(
            self.hwnd,
            InputDialogLabels {
                title: "Logowanie HTTP",
                field: "Użytkownik:",
                instructions: Some(&prompt),
                accept: "Dalej",
                cancel: "Anuluj",
            },
            "",
            Some(&self.nvda),
        )?;
        let password = run_input_dialog(
            self.hwnd,
            InputDialogLabels {
                title: "Logowanie HTTP",
                field: "Hasło:",
                instructions: Some(&prompt),
                accept: "Zaloguj",
                cancel: "Anuluj",
            },
            "",
            Some(&self.nvda),
            false,
            true,
            None,
        )?;
        Some((name, password))
    }

    unsafe fn save_page_anyway(&self) -> bool {
        show_choice_prompt(
            self.hwnd,
            "Pobierz z linku",
            vec![
                "Ten adres prowadzi do strony internetowej, a nie do pliku.".into(),
                "Nagranie ze strony pobierzesz poleceniem „Pobierz multimedia”.".into(),
            ],
            vec![
                DialogButton { id: ID_DIALOG_CANCEL, label: "&Nie zapisuj", is_default: true },
                DialogButton { id: ID_DIALOG_YES, label: "&Zapisz stronę jako HTML", is_default: false },
            ],
            Some(&self.nvda),
        ) == ID_DIALOG_YES
    }

    unsafe fn submit_link(&mut self, panel: usize, mut url: Url) -> io::Result<()> {
        let mut login = None;
        let mut stream = !matches!(url.scheme(), "http" | "https");
        while !stream {
            let (target, auth) = (url.clone(), login.clone());
            let Some(response) = run_read_only_worker(
                self.hwnd,
                "Pobierz z linku",
                vec!["Łączenie z serwerem".into()],
                &self.nvda,
                move |_| request(target, auth.as_ref(), true),
            )?
            else {
                return Ok(());
            };
            let response = response?;
            if response.url().origin() != url.origin() {
                login = None;
            }
            url = response.url().clone();
            if response.status().as_u16() == 401 {
                let challenges = response.headers().get_all("www-authenticate");
                if challenges.iter().next().is_some()
                    && !challenges.iter().any(|h| {
                        h.to_str()
                            .is_ok_and(|s| s.to_ascii_lowercase().contains("basic"))
                    })
                {
                    return Err(io::Error::other(
                        "Serwer nie obsługuje logowania HTTP Basic.",
                    ));
                }
                let Some(auth) = self.login(&url, login.is_some()) else {
                    return Ok(());
                };
                login = Some(auth);
                continue;
            }
            if !response.status().is_success() {
                return Err(io::Error::other(format!(
                    "Serwer zwrócił HTTP {}.",
                    response.status()
                )));
            }
            stream = stream_response(&response);
            if !stream {
                let page = unexpected_page(&url, &response);
                if page && !self.save_page_anyway() {
                    return Ok(());
                }
                let mut name = download_name(
                    &url,
                    response
                        .headers()
                        .get(CONTENT_DISPOSITION)
                        .and_then(|v| v.to_str().ok())
                        .unwrap_or(""),
                );
                if page {
                    name.push_str(".html");
                }
                return self.save_downloads(panel, vec![Download::File(response, name)]);
            }
        }
        let folder = self.panels[panel].current_dir_owned().ok_or_else(|| {
            io::Error::other("Do nagrania otwórz folder na dysku lub dysku mapowanym.")
        })?;
        if let Some(preview) = &mut self.media_preview {
            preview.stop();
        }
        stream_player::launch(
            stream_player::Source::Direct {
                url: url.into(),
                login,
            },
            folder,
            false,
        )
    }

    pub(super) unsafe fn download_link(&mut self, panel: usize) {
        if !self.download_destination(panel) {
            return;
        }
        let Some(text) = self.link_input(false) else {
            return;
        };
        let Some(url) = parsed_link(&text) else {
            self.report_error("Nieprawidłowy adres. Wpisz link bez danych logowania.");
            return;
        };
        if let Err(e) = self.submit_link(panel, url) {
            self.report_error(e);
        }
    }

    pub(super) unsafe fn find_media(&mut self, panel: usize) {
        let Some(input) = self.link_input(true) else {
            return;
        };
        let query = match query(&input) {
            Ok(q) => q,
            Err(e) => {
                self.report_error(e);
                return;
            }
        };
        let items = match run_read_only_worker(
            self.hwnd,
            "Pobierz multimedia",
            vec!["Wyszukuję multimedia przez yt-dlp".into()],
            &self.nvda,
            move |cancel| lookup(&query, cancel),
        ) {
            Ok(Some(Ok(items))) => items,
            Ok(None) => return,
            Ok(Some(Err(e))) | Err(e) => {
                self.report_error(e);
                return;
            }
        };
        let count = items.len();
        let p = &mut self.panels[panel];
        let (origin, selected) = match &p.location {
            PanelLocation::Media(list) => (list.origin.clone(), list.selected.clone()),
            _ => (
                p.saved_location().clone(),
                p.selected_entry().and_then(|e| e.path.clone()),
            ),
        };
        p.leave_search();
        p.marked.clear();
        p.range_selection = None;
        self.reset_panel_filter(panel);
        self.open_visit(
            panel,
            panel_navigation::Visit::to_location(
                PanelLocation::Media(Arc::new(Results {
                    origin,
                    selected,
                    items,
                })),
                None,
            ),
        );
        self.notify(format!(
            "Znaleziono {}. F3 podgląd, F5 pobierz, Escape powrót.",
            pluralized_elements(count)
        ));
    }

    fn download_destination(&mut self, panel: usize) -> bool {
        let p = &self.panels[panel];
        if !p.is_search_active()
            && (command_context::writable_directory(&p.location) || p.partition_writable())
        {
            return true;
        }
        self.notify("Najpierw otwórz zapisywalny folder w panelu docelowym.");
        false
    }

    pub(super) unsafe fn media_result_action(&mut self, panel: usize, action: PanelAction) -> bool {
        let p = &self.panels[panel];
        let PanelLocation::Media(list) = &p.location else {
            return false;
        };
        match action {
            PanelAction::ExitSearch | PanelAction::Up => self.open_visit(panel, list.back()),
            PanelAction::Open | PanelAction::Copy => {
                if p.only_hidden_marks() && action == PanelAction::Copy {
                    self.notify(panel_filter::HIDDEN_MARKS_MESSAGE);
                    return true;
                }
                let rows = if action == PanelAction::Open || p.marked.is_empty() {
                    p.selected_entry().into_iter().collect::<Vec<_>>()
                } else {
                    p.visible_entries()
                        .filter(|e| e.mark_key().is_some_and(|k| p.marked.contains(k)))
                        .collect()
                };
                let items: Vec<_> = rows
                    .into_iter()
                    .filter_map(|row| list.find(row.path.as_ref()?))
                    .cloned()
                    .collect();
                if items.is_empty() {
                    self.notify("Wybierz nagranie.");
                    return true;
                }
                if action == PanelAction::Open && !items[0].live {
                    self.show_file_preview(panel);
                    return true;
                }
                let dst = 1 - panel;
                if !self.download_destination(dst) {
                    return true;
                }
                if items.iter().any(|i| i.live) {
                    if items.len() != 1 {
                        self.notify("Wybierz jedną transmisję na żywo do nagrania.");
                        return true;
                    }
                    let Some(folder) = self.panels[dst].current_dir_owned() else {
                        self.notify("Do nagrania otwórz folder na dysku w drugim panelu.");
                        return true;
                    };
                    let item = items.into_iter().next().unwrap();
                    if let Some(preview) = &mut self.media_preview {
                        preview.stop();
                    }
                    if let Err(e) = stream_player::launch(
                        stream_player::Source::Service(item),
                        folder,
                        action == PanelAction::Copy,
                    ) {
                        self.report_error(e);
                    }
                } else if let Err(e) =
                    self.save_downloads(dst, items.into_iter().map(Download::Media).collect())
                {
                    self.report_error(e);
                }
            }
            _ => return false,
        }
        true
    }

    unsafe fn save_downloads(&mut self, panel: usize, files: Vec<Download>) -> io::Result<()> {
        let tmp = if self.panels[panel].current_dir().is_none() {
            Some(tempfile::tempdir()?)
        } else {
            None
        };
        let folder = match &tmp {
            Some(t) => t.path().to_owned(),
            None => self.panels[panel].current_dir_owned().unwrap(),
        };
        let total = files.len();
        let sent_later = tmp.is_some();
        let (published, paths) = mpsc::channel();
        let outcome = run_progress_dialog(
            self.hwnd,
            "Pobieranie",
            vec!["Przygotowuję pobieranie".into()],
            Some(&self.nvda),
            ProgressDialogOptions::preparation(),
            move |hwnd, sender, flag, _| {
                let batch = save_all(files, &folder, &flag, |i, title, status, p| {
                    let percent = p.map(|p| ((i * 100 + usize::from(p)) / total) as u8);
                    let _ = sender.send(ProgressEvent::Measured(
                        vec![format!("Pobieranie, plik {} z {total}", i + 1), title.into(), status],
                        percent,
                    ));
                    PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
                });
                let lines = batch.report(sent_later);
                let speech = lines[0].clone();
                let outcome = if batch.canceled {
                    WorkerOutcome::Canceled
                } else if batch.failed.is_empty() {
                    WorkerOutcome::Success
                } else {
                    WorkerOutcome::Error(speech.clone())
                };
                let _ = published.send(batch.saved);
                let _ = sender.send(ProgressEvent::Finished { lines, speech, outcome });
                PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
            },
        )?;
        let paths = paths.try_iter().flatten().collect::<Vec<_>>();
        if !paths.is_empty() {
            if tmp.is_some() {
                if outcome == WorkerOutcome::Canceled {
                    return Ok(());
                }
                self.transfer_targets(
                    None,
                    transfer_destinations::Destination::Panel(panel),
                    None,
                    paths,
                    false,
                    false,
                );
            } else {
                self.refresh_panel_after_mutation(panel, paths.first().cloned())?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::net::TcpListener;

    #[test]
    fn scratch_of_a_finished_run_is_removed_and_a_running_one_stays() {
        let root = tempfile::tempdir().unwrap();
        let (dead, lock) = scratch(root.path()).unwrap();
        fs::create_dir(dead.join("_MEI1")).unwrap();
        fs::write(dead.join("_MEI1/python.dll"), b"x").unwrap();
        drop(lock);
        // The child holds the lock even after our own handles are closed.
        let (running, lock) = scratch(root.path()).unwrap();
        fs::create_dir(running.join("_MEI1")).unwrap();
        let mut child = Command::new("ping.exe")
            .args(["-n", "30", "127.0.0.1"])
            .stdin(lock)
            .stdout(Stdio::null())
            .creation_flags(CREATE_NO_WINDOW_FLAG)
            .spawn()
            .unwrap();
        let (_new, _lock) = scratch(root.path()).unwrap();
        let gone = |path: &Path| {
            (0..100).any(|_| {
                thread::sleep(Duration::from_millis(20));
                !path.exists()
            })
        };
        assert!(gone(&dead));
        thread::sleep(Duration::from_millis(300));
        assert!(running.join("_MEI1").exists());
        child.kill().unwrap();
        child.wait().unwrap();
        let _ = scratch(root.path()).unwrap();
        assert!(gone(&running));
    }

    #[test]
    #[ignore = "Uses the verified yt-dlp binary and a local test fixture"]
    fn yt_dlp_detects_and_downloads_a_loopback_fixture() {
        let link = std::env::var("AMIGAFM_LOCAL_MEDIA_FIXTURE").unwrap();
        assert_eq!(web(&link).unwrap().host_str(), Some("127.0.0.1"));
        let cancel = AtomicBool::new(false);
        let items = lookup(&link, &cancel).unwrap();
        assert_eq!(items.len(), 1);
        let stage = tempfile::tempdir().unwrap();
        let output = Download::Media(items.into_iter().next().unwrap())
            .save(stage.path(), &cancel, |_, _| {})
            .unwrap();
        assert!(fs::metadata(&output).unwrap().len() > 1024);
        assert_eq!(output.extension(), Some(OsStr::new("mp3")));
    }

    #[test]
    #[ignore = "Uses the verified yt-dlp binary and a local page containing two players"]
    fn yt_dlp_selects_the_second_embedded_track() {
        let link = std::env::var("AMIGAFM_LOCAL_MULTI_FIXTURE").unwrap();
        assert_eq!(web(&link).unwrap().host_str(), Some("127.0.0.1"));
        let items = lookup(&link, &AtomicBool::new(false)).unwrap();
        assert_eq!(items.len(), 2);
        assert_eq!(items[1].playlist_index, Some(2));
        let (mut command, _file) = yt_command().unwrap();
        command.args(["--skip-download", "--print", "%(url)s"]);
        items[1].select(&mut command);
        let mut urls = vec![];
        run_yt(&mut command, &AtomicBool::new(false), |line| {
            urls.push(line.to_string());
            Ok(())
        })
        .unwrap();
        assert_eq!(urls.len(), 1);
        assert!(urls[0].ends_with("/second.mp3"));
    }

    #[test]
    fn only_supported_urls_are_prefilled() {
        for link in [
            "http://localhost:80/x",
            "https://host/a b",
            "rtsp://host/test",
            "rtp://239.1.2.3:5004",
        ] {
            assert!(parsed_link(link).is_some());
        }
        for link in [
            "file:///C:/test.mp3",
            "zwykły tekst",
            "http://user:pass@example.org",
            "http://a\nhttp://b",
        ] {
            assert!(parsed_link(link).is_none());
        }
        assert_eq!(query("radio jazz").unwrap(), "ytsearch30:radio jazz");
        assert_eq!(query("scsearch:muzyka").unwrap(), "scsearch30:muzyka");
        assert!(query("file:///C:/test").is_err());
    }

    #[test]
    fn duplicate_titles_mark_distinct_webpages_and_not_resolved_urls() {
        let first=parse_item(r#"{"title":"Radio","webpage_url":"https://example.org/a","url":"https://cdn.invalid/file","is_live":true}"#).unwrap();
        let second = parse_item(r#"{"title":"Radio","url":"https://example.org/b"}"#).unwrap();
        let list = Results {
            origin: PanelLocation::Drives,
            selected: None,
            items: vec![first, second],
        };
        let entries = list.entries();
        assert_ne!(entries[0].mark_key(), entries[1].mark_key());
        assert!(entries[0].name.contains("na żywo"));
        assert_eq!(
            list.find(entries[0].mark_key().unwrap()).unwrap().url,
            "https://example.org/a"
        );
        assert_eq!(list.back().location(), &PanelLocation::Drives);
    }

    fn serve(answers: Vec<String>) -> (Url, thread::JoinHandle<()>) {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let base = Url::parse(&format!("http://{}/", listener.local_addr().unwrap())).unwrap();
        let server = thread::spawn(move || {
            for answer in answers {
                let (mut socket, _) = listener.accept().unwrap();
                BufReader::new(&socket).lines().map(Result::unwrap).take_while(|s| !s.is_empty()).for_each(drop);
                write!(socket, "HTTP/1.1 200 OK\r\nConnection: close\r\n{answer}").unwrap();
            }
        });
        (base, server)
    }

    #[test]
    fn a_failed_item_does_not_stop_the_rest_and_is_named() {
        let (base, server) = serve(vec![
            "Content-Length: 3\r\n\r\nabc".into(),
            // Shorter than announced, like a broken transfer.
            "Content-Length: 9\r\n\r\nabc".into(),
            "Content-Length: 3\r\n\r\nabc".into(),
        ]);
        let files = || ["a.txt", "b.txt", "c.txt"].map(|name| {
            Download::File(request(base.join(name).unwrap(), None, false).unwrap(), name.into())
        });
        let tmp = tempfile::tempdir().unwrap();
        let mut seen = Vec::new();
        let batch = save_all(files().into(), tmp.path(), &AtomicBool::new(false), |i, _, _, _| seen.push(i));
        server.join().unwrap();
        seen.dedup();
        assert_eq!(seen, [0, 1, 2]);
        assert_eq!(batch.saved, [tmp.path().join("a.txt"), tmp.path().join("c.txt")]);
        assert_eq!(fs::read_dir(tmp.path()).unwrap().count(), 2);
        let lines = batch.report(false);
        assert_eq!(lines[0], "Pobrano 2 z 3. Nie udało się: b.txt.");
        assert!(lines[1].starts_with("b.txt: "));
        assert_eq!(lines.len(), 2);
    }

    #[test]
    fn download_reports_never_hide_failures_or_cancellation() {
        let batch = |saved: usize, failed: usize, untried, canceled| Batch {
            saved: vec![PathBuf::from("x"); saved],
            failed: (1..=failed).map(|i| (format!("N{i}"), "powód".into())).collect(),
            untried,
            stopped: Some("braku miejsca na dysku"),
            canceled,
        };
        assert_eq!(batch(2, 0, 0, false).report(false), ["Pobieranie ukończone. Liczba plików: 2."]);
        assert_eq!(batch(0, 1, 0, false).report(false), ["Błąd pobierania: N1: powód"]);
        assert_eq!(batch(1, 6, 0, false).report(false)[0],
            "Pobrano 1 z 7. Nie udało się: N1; N2; N3; N4; N5; i jeszcze 1.");
        assert!(batch(1, 1, 3, false).report(false)[0].ends_with("Przerwano z powodu braku miejsca na dysku. Nie próbowano pobrać: 3."));
        assert_eq!(batch(2, 1, 3, true).report(false),
            ["Anulowano pobieranie. Wcześniej zapisano 2 z 6. Nie udało się: N1.", "N1: powód"]);
        assert_eq!(batch(0, 1, 1, true).report(false)[0], "Anulowano pobieranie. Nie udało się: N1.");
        assert_eq!(batch(2, 0, 3, true).report(false), ["Anulowano pobieranie. Wcześniej zapisano 2 z 5."]);
        assert!(batch(2, 0, 3, true).report(true)[0].ends_with("nic nie wysłano."));
    }

    #[test]
    fn only_a_full_disk_and_a_lost_network_are_told_apart() {
        let kind = |text| yt_error(text).kind();
        assert_eq!(kind("ERROR: unable to write data: [Errno 28] No space left on device"), io::ErrorKind::StorageFull);
        assert_eq!(kind("ERROR: [WinError 112] Za mało miejsca na dysku"), io::ErrorKind::StorageFull);
        assert_eq!(kind("ERROR: Unable to download webpage: [Errno 11001] getaddrinfo failed"), io::ErrorKind::NotConnected);
        assert_eq!(kind("ERROR: [youtube] x: Private video. Sign in"), io::ErrorKind::Other);
    }

    #[test]
    fn only_pages_without_a_file_name_need_a_confirmation() {
        let page = "Content-Type: text/html; charset=utf-8\r\n";
        let cases = [
            ("watch?v=1", page.to_owned(), true),
            ("", page.to_owned(), true),
            ("nagranie.mp3", page.to_owned(), true),
            ("strona.html", page.to_owned(), false),
            ("Strona.HTM?x=1", page.to_owned(), false),
            ("get", format!("{page}Content-Disposition: attachment; filename=a.html\r\n"), false),
            ("nagranie.mp3", "Content-Type: audio/mpeg\r\n".to_owned(), false),
            ("plik", String::new(), false),
        ];
        let (base, server) = serve(cases.iter().map(|(_, h, _)| format!("{h}Content-Length: 0\r\n\r\n")).collect());
        for (path, _, expected) in &cases {
            let url = base.join(path).unwrap();
            let response = request(url.clone(), None, false).unwrap();
            assert_eq!(unexpected_page(&url, &response), *expected, "{path}");
        }
        server.join().unwrap();
    }

    #[test]
    fn names_stay_inside_the_destination() {
        let u = Url::parse("https://example.org/nowy%20plik.mp3?tracking").unwrap();
        assert_eq!(download_name(&u, ""), "nowy plik.mp3");
        assert_eq!(
            download_name(&u, "attachment; filename*=UTF-8''%C5%81%C3%B3d%C5%BA.wav"),
            "Łódź.wav"
        );
        for raw in [
            "CON.txt",
            "../..",
            "C:\\tmp\\a.exe",
            "file:stream",
            "..",
            "/test",
        ] {
            assert!(file_apps::validate_filename(&safe_name(raw)).is_ok());
        }
    }

    #[test]
    fn local_basic_auth_download_keeps_existing_files_and_cleans_up_on_cancel() {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let link = Url::parse(&format!("http://{}/a.txt", listener.local_addr().unwrap())).unwrap();
        let server = thread::spawn(move || {
            for attempt in 0..3 {
                let (mut socket, _) = listener.accept().unwrap();
                let mut lines = BufReader::new(&socket).lines();
                let auth = lines
                    .by_ref()
                    .map(Result::unwrap)
                    .take_while(|s| !s.is_empty())
                    .any(|s| s.eq_ignore_ascii_case("Authorization: Basic dTpw"));
                assert_eq!(auth, attempt != 0);
                let header = if auth {
                    "200 OK"
                } else {
                    "401 Unauthorized\r\nWWW-Authenticate: Basic realm=\"test\""
                };
                write!(
                    socket,
                    "HTTP/1.1 {header}\r\nConnection: close\r\nContent-Length: 3\r\n\r\nabc"
                )
                .unwrap();
            }
        });
        let tmp = tempfile::tempdir().unwrap();
        fs::write(tmp.path().join("a.txt"), "old").unwrap();
        let login = ("u".to_string(), "p".to_string());
        assert_eq!(request(link.clone(), None, false).unwrap().status(), 401);
        for cancel in [true, false] {
            let response = request(link.clone(), Some(&login), false).unwrap();
            let saved = Download::File(response, "a.txt".into()).save(
                tmp.path(),
                &AtomicBool::new(cancel),
                |_, _| {},
            );
            if cancel {
                assert_eq!(saved.unwrap_err().kind(), io::ErrorKind::Interrupted);
            } else {
                assert_eq!(fs::read(saved.unwrap()).unwrap(), b"abc");
            }
        }
        server.join().unwrap();
        assert_eq!(fs::read(tmp.path().join("a.txt")).unwrap(), b"old");
        assert_eq!(fs::read_dir(tmp.path()).unwrap().count(), 2);
    }
}

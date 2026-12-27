//! Per-user, side-by-side updates. Never write into the application directory.
//! Only known Un4seen DLLs, the Gyan essentials pair and the official yt-dlp executable.
use super::{
    AppState, Library, admin_launch, application_update, audio_conversion, exe_details, protect_secret,
    unprotect_secret,
};
use reqwest::{
    StatusCode,
    blocking::Client,
    header::{HeaderValue, IF_MODIFIED_SINCE, LAST_MODIFIED},
    redirect::Policy,
};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use std::fs::{self, File, OpenOptions};
use std::io::{self, Cursor, Read, Write};
use std::os::windows::fs::{MetadataExt, OpenOptionsExt};
use std::path::{Path, PathBuf};
use std::sync::{Mutex, OnceLock, mpsc};
use std::time::Duration;
use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_REPARSE_POINT, FILE_SHARE_READ};
use windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled;
use windows_sys::Win32::UI::WindowsAndMessaging::{KillTimer, SetTimer};

pub(super) const RESULT_TIMER: usize = 1411;
pub(super) const DESCRIPTION: &str = "Sprawdź i pobierz w tle biblioteki BASS, FFmpeg, FFprobe i yt-dlp. Automatyczne aktualizacje włączysz lub wyłączysz na karcie Audio";
const BASS: &[&str] = &[
    "bass", "bassalac", "bassape", "bassdsd", "bassflac", "basshls", "bassmidi", "bassopus",
    "basswebm", "basswma", "basswv",
];
const API: &str = "https://api.github.com/repos/GyanD/codexffmpeg/releases/latest";
const MIB: u64 = 1024 * 1024;
const DAY: Duration = Duration::from_secs(86400);
const RETRY_DELAY: Duration = Duration::from_secs(15 * 60);

// Generation zero retains the on-disk layout of 0.6.2. Never remove,
// overwrite or follow a broken installation while trying to repair it.
fn generation_dir(root: &Path, stem: &str, generation: u16) -> PathBuf {
    if generation == 0 {
        root.join(stem)
    } else {
        root.join(format!("{stem}-repair-{generation}"))
    }
}

const PAIR_FILES: &[&str] = &["ffmpeg.exe", "ffprobe.exe", "README.txt", "LICENSE"];

/// Remove versions replaced at least a day ago and stages of interrupted updates.
/// Call it with the update lock and YT_LOCK held, before downloading anything.
fn remove_unused(root: &Path) {
    let bass: Vec<_> = BASS.iter().map(|name| format!("{name}.dll")).collect();
    let mut families: Vec<(String, PathBuf, Vec<&str>)> = Vec::new();
    // Another instance could still be opening the version from a marker changed lately.
    // Without a readable marker nobody knows what is in use, so keep everything.
    let settled = |marker: &str| unchanged_for_a_day(&root.join(marker));
    if settled("ffmpeg.active")
        && let Some(dir) = Pair::load(root).and_then(|pair| pair.dir(root).ok())
    {
        families.push(("ffmpeg-".into(), dir, PAIR_FILES.to_vec()));
    }
    if settled("yt-dlp.active")
        && let Some(dir) = Downloader::load(root).and_then(|tool| tool.dir(root).ok())
    {
        families.push(("yt-dlp-".into(), dir, vec!["yt-dlp.exe"]));
    }
    for (name, file) in BASS.iter().zip(&bass) {
        if settled(&format!("{name}.version"))
            && let Some((_, dir)) = marked_bass(root, name)
        {
            families.push((format!("{name}-"), dir, vec![file]));
        }
    }
    families.retain(|(_, current, _)| current.is_dir());

    for entry in fs::read_dir(root).into_iter().flatten().flatten() {
        let name = entry.file_name();
        let Some(name) = name.to_str() else { continue };
        let files = if name.strip_prefix(".tmp").is_some_and(|id| {
            id.len() == 6 && id.bytes().all(|c| c.is_ascii_alphanumeric())
        }) {
            let mut files = [PAIR_FILES, &["yt-dlp.exe"]].concat();
            files.extend(bass.iter().map(String::as_str));
            files
        } else if let Some((_, current, files)) = families
            .iter()
            .find(|(prefix, ..)| is_generation(name, prefix))
            && !current
                .file_name()
                .is_some_and(|current| current.eq_ignore_ascii_case(name))
        {
            files.clone()
        } else {
            continue;
        };
        let dir = entry.path();
        if unchanged_for_a_day(&dir) {
            let _ = remove_known(&dir, &files);
        }
    }
}

fn unchanged_for_a_day(path: &Path) -> bool {
    let old = |time: io::Result<std::time::SystemTime>| {
        time.is_ok_and(|t| t.elapsed().is_ok_and(|age| age >= DAY))
    };
    fs::symlink_metadata(path).is_ok_and(|m| old(m.created()) && old(m.modified()))
}

// The names made by generation_dir. BASS is named after its version, the others after a hash.
fn is_generation(name: &str, prefix: &str) -> bool {
    let Some(id) = name.strip_prefix(prefix) else {
        return false;
    };
    let id = match id.split_once("-repair-") {
        Some((id, n)) if n.parse::<u16>().is_ok_and(|n| n > 0) => id,
        Some(_) => return false,
        None => id,
    };
    if BASS.contains(&prefix.trim_end_matches('-')) {
        id.parse::<u64>().is_ok()
    } else {
        id.len() == 64 && id.bytes().all(|c| c.is_ascii_hexdigit())
    }
}

// A directory with anything unexpected stays. The first file in use also stops it.
fn remove_known(dir: &Path, files: &[&str]) -> io::Result<()> {
    if !fs::symlink_metadata(dir)?.is_dir() || is_link(dir) {
        return Err(invalid());
    }
    let mut found = Vec::new();
    for entry in fs::read_dir(dir)? {
        let entry = entry?;
        let known = files.iter().position(|file| entry.file_name() == *file);
        let (Some(known), true) = (known, entry.metadata()?.is_file()) else {
            return Err(invalid());
        };
        found.push((known, entry.path()));
    }
    found.sort_unstable();
    for (_, path) in found {
        fs::remove_file(path)?;
    }
    fs::remove_dir(dir)
}

fn publish_verified(
    root: &Path,
    stem: &str,
    stage: &Path,
    verify: impl Fn(&Path) -> bool,
) -> io::Result<u16> {
    for generation in 0..=128 {
        let dir = generation_dir(root, stem, generation);
        match fs::symlink_metadata(&dir) {
            Ok(m) => {
                if m.is_dir()
                    && m.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT == 0
                    && verify(&dir)
                {
                    return Ok(generation);
                }
            }
            Err(error) if error.kind() == io::ErrorKind::NotFound => {
                fs::rename(stage, &dir)?;
                if !verify(&dir) {
                    return Err(invalid());
                }
                return Ok(generation);
            }
            Err(error) => return Err(error),
        }
    }
    Err(invalid())
}

pub(super) fn unavailable() -> Option<&'static str> {
    admin_launch::elevated()
        .then_some("Do aktualizacji multimediów uruchom Amigę bez uprawnień administratora")
}

fn user_root() -> Option<PathBuf> {
    if unavailable().is_some() {
        return None;
    }
    let base = PathBuf::from(std::env::var_os("LOCALAPPDATA")?);
    if !base.is_absolute() || base.starts_with(r"\\") {
        return None;
    }
    let app = base.join("AmigaFmNative");
    let root = app.join("Multimedia");
    if [&base, &app, &root].into_iter().any(|dir| is_link(dir)) {
        return None;
    }
    Some(root)
}

fn is_link(path: &Path) -> bool {
    fs::symlink_metadata(path)
        .is_ok_and(|m| m.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0)
}

fn invalid() -> io::Error {
    io::ErrorKind::InvalidData.into()
}

fn read_small(path: &Path) -> Option<String> {
    let file = locked(path, 8192).ok()?;
    io::read_to_string(file).ok()
}

fn locked(path: &Path, max: u64) -> io::Result<File> {
    if is_link(path) {
        return Err(invalid());
    }
    let file = OpenOptions::new()
        .read(true)
        .share_mode(FILE_SHARE_READ)
        .open(path)?;
    if !(1..=max).contains(&file.metadata()?.len()) {
        return Err(invalid());
    }
    Ok(file)
}

fn atomic_write(root: &Path, name: &str, data: &[u8]) -> io::Result<()> {
    let mut tmp = tempfile::NamedTempFile::new_in(root)?;
    tmp.write_all(data)?;
    tmp.as_file().sync_all()?;
    tmp.persist(root.join(name)).map_err(|e| e.error)?;
    Ok(())
}

fn client() -> io::Result<Client> {
    Client::builder()
        .https_only(true)
        .user_agent(concat!("AmigaFM-Media/", env!("CARGO_PKG_VERSION")))
        .connect_timeout(Duration::from_secs(6))
        .timeout(Duration::from_secs(180))
        .redirect(Policy::custom(|r| {
            if r.previous().len() >= 5
                || r.previous().first().and_then(|u| u.host_str()) != Some("github.com")
                || !application_update::permitted_download_host(r.url())
            {
                r.error("unexpected redirect")
            } else {
                r.follow()
            }
        }))
        .build()
        .map_err(io::Error::other)
}

fn download(client: &Client, url: &str, limit: u64) -> io::Result<Vec<u8>> {
    download_newer(client, url, limit, None)?
        .map(|(bytes, _)| bytes)
        .ok_or_else(invalid)
}

/// None when the file has not changed since the given date.
fn download_newer(
    client: &Client,
    url: &str,
    limit: u64,
    since: Option<HeaderValue>,
) -> io::Result<Option<(Vec<u8>, Option<HeaderValue>)>> {
    let mut request = client.get(url);
    let conditional = since.is_some();
    if let Some(date) = since {
        request = request.header(IF_MODIFIED_SINCE, date);
    }
    if limit <= 8 * MIB {
        request = request.timeout(Duration::from_secs(18));
    }
    let response = request
        .send()
        .and_then(|r| r.error_for_status())
        .map_err(io::Error::other)?;
    if conditional && response.status() == StatusCode::NOT_MODIFIED {
        return Ok(None);
    }
    if response.content_length().is_some_and(|n| n > limit) {
        return Err(invalid());
    }
    let modified = response.headers().get(LAST_MODIFIED).cloned();
    let mut bytes = Vec::new();
    response.take(limit + 1).read_to_end(&mut bytes)?;
    if bytes.is_empty() || bytes.len() as u64 > limit {
        return Err(invalid());
    }
    Ok(Some((bytes, modified)))
}

type Archive<'a> = zip::ZipArchive<Cursor<&'a [u8]>>;

// Never construct a destination from archive paths. Explicit file allowlist and extraction limits.
fn extract(zip: &mut Archive<'_>, member: &str, output: &Path, max: u64) -> io::Result<()> {
    let mut entry = zip.by_name(member).map_err(|_| invalid())?;
    let size = entry.size();
    if !entry.is_file() || entry.is_symlink() || !(1..=max).contains(&size) {
        return Err(invalid());
    }
    let mut file = File::create_new(output)?;
    if io::copy(&mut entry.by_ref().take(size + 1), &mut file)? != size {
        return Err(invalid());
    }
    file.sync_all()
}

fn x64(file: &mut File) -> io::Result<()> {
    use std::io::{Seek, SeekFrom};
    let mut header = [0; 64];
    file.read_exact(&mut header)?;
    let offset = u32::from_le_bytes(header[60..].try_into().unwrap());
    if &header[..2] != b"MZ" || offset > 1024 * 1024 {
        return Err(invalid());
    }
    file.seek(SeekFrom::Start(u64::from(offset)))?;
    let mut pe = [0; 6];
    file.read_exact(&mut pe)?;
    file.rewind()?;
    if &pe != b"PE\0\0\x64\x86" {
        return Err(invalid());
    }
    Ok(())
}

fn verified_bass(path: &Path, name: &str) -> Option<(u64, File)> {
    if !BASS.contains(&name) {
        return None;
    }
    let mut guard = locked(path, 4 * MIB).ok()?;
    x64(&mut guard).ok()?;
    let version = exe_details::verified_bass_version(path, &guard, name)?;
    Some((version, guard))
}

fn marked_bass(root: &Path, name: &str) -> Option<(u64, PathBuf)> {
    let marker = read_small(&root.join(format!("{name}.version")))?;
    let (version, generation) = match marker.split_once('+') {
        Some((version, n)) => (version.parse::<u64>().ok()?, n.parse::<u16>().ok()?),
        None => (marker.parse::<u64>().ok()?, 0),
    };
    let dir = generation_dir(root, &format!("{name}-{version}"), generation);
    Some((version, dir))
}

fn active_bass(root: &Path, name: &str, minimum: u64) -> Option<(PathBuf, File, u64)> {
    let (version, dir) = marked_bass(root, name)?;
    if version <= minimum {
        return None;
    }
    if is_link(&dir) || fs::read_dir(&dir).ok()?.count() != 1 {
        return None;
    }
    let path = dir.join(format!("{name}.dll"));
    let (actual, guard) = verified_bass(&path, name)?;
    (actual == version).then_some((path, guard, actual))
}

pub(super) fn bass_plugin(installed: &Path) -> Option<(PathBuf, File)> {
    if std::env::var_os("AMIGAFM_BASS_DLL").is_some() {
        return None;
    }
    let name = installed.file_stem()?.to_str()?;
    let exe = std::env::current_exe().ok()?;
    if installed.parent() != exe.parent() || !BASS.contains(&name) {
        return None;
    }
    let root = user_root()?;
    if !root.join(format!("{name}.version")).is_file() {
        return None;
    }
    let (base, _) = verified_bass(installed, name)?;
    let (path, file, _) = active_bass(&root, name, base)?;
    Some((path, file))
}

pub(super) unsafe fn bass_library() -> Option<(Library, PathBuf)> {
    let installed = std::env::current_exe().ok()?.with_file_name("bass.dll");
    let (path, _guard) = bass_plugin(&installed)?;
    Some((Library::new(path).ok()?, installed))
}

fn install_bass(root: &Path, name: &str, base: u64, bytes: &[u8]) -> io::Result<bool> {
    let mut zip = Archive::new(Cursor::new(bytes)).map_err(|_| invalid())?;
    let stage = tempfile::tempdir_in(root)?;
    let file = format!("{name}.dll");
    let path = stage.path().join(&file);
    extract(&mut zip, &format!("x64/{file}"), &path, 4 * MIB)?;
    let (version, guard) = verified_bass(&path, name).ok_or_else(invalid)?;
    let current = active_bass(root, name, base).map_or(base, |(_, _, v)| v);
    if version <= current {
        return Ok(false);
    }
    drop(guard);
    let generation = publish_verified(root, &format!("{name}-{version}"), stage.path(), |dir| {
        !is_link(dir)
            && fs::read_dir(dir).is_ok_and(|entries| entries.count() == 1)
            && verified_bass(&dir.join(&file), name).is_some_and(|(v, _)| v == version)
    })?;
    let marker = if generation == 0 {
        version.to_string()
    } else {
        format!("{version}+{generation}")
    };
    atomic_write(root, &format!("{name}.version"), marker.as_bytes())?;
    Ok(true)
}

fn update_bass(client: &Client, root: &Path, installed: &Path, name: &str) -> io::Result<bool> {
    let path = installed.join(format!("{name}.dll"));
    if !path.is_file() {
        return Ok(false);
    }
    let (base, _) = verified_bass(&path, name).ok_or_else(invalid)?;
    let Some((bytes, modified)) = download_newer(
        client,
        &format!("https://www.un4seen.com/files/{name}24.zip"),
        8 * MIB,
        seen_bass(root, name, base),
    )?
    else {
        return Ok(false);
    };
    let updated = install_bass(root, name, base, &bytes)?;
    if let Some(modified) = modified.as_ref().and_then(|date| date.to_str().ok()) {
        let _ = remember_bass(root, name, base, modified);
    }
    Ok(updated)
}

fn usable_bass(root: &Path, name: &str, base: u64) -> u64 {
    active_bass(root, name, base).map_or(base, |(_, _, version)| version)
}

// The date of the last checked archive, with the version that was at least as new.
fn remember_bass(root: &Path, name: &str, base: u64, modified: &str) -> io::Result<()> {
    let version = usable_bass(root, name, base);
    atomic_write(
        root,
        &format!("{name}.source"),
        format!("{version}\n{modified}").as_bytes(),
    )
}

// A damaged copy or an older program needs the archive again, even an unchanged one.
fn seen_bass(root: &Path, name: &str, base: u64) -> Option<HeaderValue> {
    let source = read_small(&root.join(format!("{name}.source")))?;
    let (version, modified) = source.split_once('\n')?;
    if version.parse::<u64>().ok()? > usable_bass(root, name, base) {
        return None;
    }
    HeaderValue::from_str(modified).ok()
}

#[derive(Deserialize)]
struct Release {
    tag_name: String,
    draft: bool,
    prerelease: bool,
    assets: Vec<Asset>,
}
#[derive(Deserialize)]
struct Asset {
    name: String,
    size: u64,
    browser_download_url: String,
    digest: Option<String>,
}
type Version = (u32, u32, u32);

fn version(text: &str) -> Option<Version> {
    if text.len() > 25 || !text.bytes().all(|c| c.is_ascii_digit() || c == b'.') {
        return None;
    }
    let mut parts = text.split('.');
    let result = (
        parts.next()?.parse().ok()?,
        parts.next()?.parse().ok()?,
        parts.next().unwrap_or("0").parse().ok()?,
    );
    parts.next().is_none().then_some(result)
}

fn bundled_version(installed: &Path) -> Version {
    locked(&installed.join("tools/ffmpeg/README.txt"), MIB)
        .and_then(io::read_to_string)
        .ok()
        .and_then(|s| {
            s.lines()
                .find_map(|line| version(line.strip_prefix("Version: ")?.split('-').next()?))
        })
        .unwrap_or((9, 1, 0))
}

impl Release {
    fn package(&self) -> io::Result<(&Asset, &str)> {
        if self.draft || self.prerelease || version(&self.tag_name).is_none() {
            return Err(invalid());
        }
        let name = format!("ffmpeg-{}-essentials_build.zip", self.tag_name);
        let mut matches = self.assets.iter().filter(|a| a.name == name);
        let asset = matches.next().ok_or_else(invalid)?;
        let url = format!(
            "https://github.com/GyanD/codexffmpeg/releases/download/{}/{name}",
            self.tag_name
        );
        let digest = asset
            .digest
            .as_deref()
            .and_then(|h| h.strip_prefix("sha256:"))
            .ok_or_else(invalid)?;
        if matches.next().is_some()
            || !(1..=256 * MIB).contains(&asset.size)
            || asset.browser_download_url != url
            || digest.len() != 64
            || !digest.bytes().all(|b| b.is_ascii_hexdigit())
        {
            return Err(invalid());
        }
        Ok((asset, digest))
    }
}

#[derive(Serialize, Deserialize)]
struct Pair {
    #[serde(default)]
    generation: u16,
    tag: String,
    digest: String,
    ffmpeg: String,
    ffprobe: String,
}

struct Active {
    dir: PathBuf,
    version: Version,
    // Pin verified files against modification for the life of this process.
    _files: [File; 2],
}

static ACTIVE: OnceLock<Active> = OnceLock::new();
// The marker of a pair that failed verification, so that it is not hashed at each use.
static REJECTED: Mutex<Option<String>> = Mutex::new(None);
pub(super) fn ffmpeg_directory() -> Option<&'static Path> {
    ACTIVE.get().map(|a| a.dir.as_path())
}

fn checked_tool(path: &Path) -> io::Result<(File, String)> {
    let mut file = locked(path, 256 * MIB)?;
    x64(&mut file)?;
    let mut hash = Sha256::new();
    io::copy(&mut file, &mut hash)?;
    Ok((file, format!("{:x}", hash.finalize())))
}

const YT_API: &str = "https://api.github.com/repos/yt-dlp/yt-dlp/releases/latest";
static YT_LOCK: std::sync::Mutex<()> = std::sync::Mutex::new(());

#[derive(Serialize, Deserialize)]
struct Downloader {
    tag: String,
    hash: String,
    generation: u16,
}

impl Downloader {
    fn load(root: &Path) -> Option<Self> {
        let text = unprotect_secret(&read_small(&root.join("yt-dlp.active"))?)?;
        serde_json::from_str(&text).ok()
    }

    fn dir(&self, root: &Path) -> io::Result<PathBuf> {
        if version(&self.tag).is_none() || self.hash.len() != 64
            || !self.hash.bytes().all(|c| c.is_ascii_hexdigit()) {
            return Err(invalid());
        }
        Ok(generation_dir(root, &format!("yt-dlp-{}", self.hash), self.generation))
    }

    fn open(&self, root: &Path) -> io::Result<(PathBuf, File)> {
        self.verify(&self.dir(root)?)
    }

    fn verify(&self, dir: &Path) -> io::Result<(PathBuf, File)> {
        if is_link(dir) || fs::read_dir(dir)?.count() != 1 { return Err(invalid()); }
        let path = dir.join("yt-dlp.exe");
        let (file, digest) = checked_tool(&path)?;
        if digest != self.hash { return Err(invalid()); }
        Ok((path, file))
    }
}

fn yt_package(release: &Release) -> io::Result<(&Asset, &str)> {
    if release.draft || release.prerelease || version(&release.tag_name).is_none() {
        return Err(invalid());
    }
    let url = format!("https://github.com/yt-dlp/yt-dlp/releases/download/{}/yt-dlp.exe", release.tag_name);
    let asset = release.assets.iter().find(|a| a.name == "yt-dlp.exe"
        && a.browser_download_url == url && (1..=96 * MIB).contains(&a.size)).ok_or_else(invalid)?;
    let digest = asset.digest.as_deref().and_then(|d| d.strip_prefix("sha256:"))
        .filter(|s| s.len() == 64 && s.bytes().all(|b| b.is_ascii_hexdigit())).ok_or_else(invalid)?;
    Ok((asset, digest))
}

fn update_downloader(client: &Client, root: &Path) -> io::Result<bool> {
    let release: Release = serde_json::from_slice(&download(client, YT_API, 4 * MIB)?)?;
    let (asset, hash) = yt_package(&release)?;
    if let Some(current) = Downloader::load(root)
        && version(&current.tag) >= version(&release.tag_name) && current.open(root).is_ok() {
        return Ok(false);
    }
    let bytes = download(client, &asset.browser_download_url, asset.size)?;
    if bytes.len() as u64 != asset.size || format!("{:x}", Sha256::digest(&bytes)) != hash {
        return Err(invalid());
    }
    let stage = tempfile::tempdir_in(root)?;
    fs::write(stage.path().join("yt-dlp.exe"), bytes)?;
    let mut tool = Downloader { tag: release.tag_name.clone(), hash: hash.into(), generation: 0 };
    tool.verify(stage.path())?;
    tool.generation = publish_verified(root, &format!("yt-dlp-{hash}"), stage.path(),
        |d| tool.verify(d).is_ok())?;
    let protected = protect_secret(&serde_json::to_string(&tool)?)?;
    atomic_write(root, "yt-dlp.active", protected.as_bytes())?;
    Ok(true)
}

pub(super) fn downloader() -> io::Result<(PathBuf, File)> {
    let root = user_root().ok_or_else(|| io::Error::other("Uruchom Amigę bez uprawnień administratora, aby użyć yt-dlp."))?;
    let _guard = YT_LOCK.lock().unwrap_or_else(std::sync::PoisonError::into_inner);
    if let Some(tool) = Downloader::load(&root)
        && let Ok(verified) = tool.open(&root) { return Ok(verified); }
    fs::create_dir_all(&root)?;
    update_downloader(&client()?, &root).map_err(|_| io::Error::other(
        "Nie udało się pobrać i sprawdzić yt-dlp. Sprawdź połączenie i wybierz Aktualizuj narzędzia multimedialne."))?;
    Downloader::load(&root).ok_or_else(invalid)?.open(&root)
}

impl Pair {
    fn load(root: &Path) -> Option<Self> {
        let data = unprotect_secret(&read_small(&root.join("ffmpeg.active"))?)?;
        serde_json::from_str(&data).ok()
    }

    fn dir(&self, root: &Path) -> io::Result<PathBuf> {
        if self.digest.len() != 64 || !self.digest.bytes().all(|c| c.is_ascii_hexdigit()) {
            return Err(invalid());
        }
        Ok(generation_dir(
            root,
            &format!("ffmpeg-{}", self.digest),
            self.generation,
        ))
    }
    fn open(&self, root: &Path, base: Version) -> io::Result<Active> {
        let version = version(&self.tag).ok_or_else(invalid)?;
        let dir = self.dir(root)?;
        self.verified(dir, version, base)
    }
    fn verified(&self, dir: PathBuf, version: Version, base: Version) -> io::Result<Active> {
        if version <= base || is_link(&dir) || fs::read_dir(&dir)?.count() != 4 {
            return Err(invalid());
        }
        let (ffmpeg, first) = checked_tool(&dir.join("ffmpeg.exe"))?;
        let (ffprobe, second) = checked_tool(&dir.join("ffprobe.exe"))?;
        if self.ffmpeg != first
            || self.ffprobe != second
            || !dir.join("README.txt").is_file()
            || !dir.join("LICENSE").is_file()
        {
            return Err(invalid());
        }
        Ok(Active {
            dir,
            version,
            _files: [ffmpeg, ffprobe],
        })
    }
}

fn usable_pair(root: &Path, base: Version, rejected: &mut Option<String>) -> Option<Active> {
    let marker = read_small(&root.join("ffmpeg.active"))?;
    if rejected.as_ref() == Some(&marker) {
        return None;
    }
    match saved_pair(root, base) {
        Ok(pair) => Some(pair),
        Err(error) => {
            // A file that is only busy for now deserves another try.
            if error.kind() == io::ErrorKind::InvalidData {
                *rejected = Some(marker);
            }
            None
        }
    }
}

fn saved_pair(root: &Path, base: Version) -> io::Result<Active> {
    Pair::load(root).ok_or_else(invalid)?.open(root, base)
}

fn install_pair(root: &Path, base: Version, release: &Release, bytes: &[u8]) -> io::Result<()> {
    let (asset, digest) = release.package()?;
    if bytes.len() as u64 != asset.size || format!("{:x}", Sha256::digest(bytes)) != digest {
        return Err(invalid());
    }
    let stage = tempfile::tempdir_in(root)?;
    let mut zip = Archive::new(Cursor::new(bytes)).map_err(|_| invalid())?;
    for (name, prefix, limit) in [
        ("ffmpeg.exe", "bin/", 256 * MIB),
        ("ffprobe.exe", "bin/", 256 * MIB),
        ("README.txt", "", MIB),
        ("LICENSE", "", MIB),
    ] {
        let member = format!(
            "ffmpeg-{}-essentials_build/{prefix}{name}",
            release.tag_name
        );
        extract(&mut zip, &member, &stage.path().join(name), limit)?;
    }
    let mut pair = Pair {
        generation: 0,
        tag: release.tag_name.clone(),
        digest: digest.into(),
        ffmpeg: checked_tool(&stage.path().join("ffmpeg.exe"))?.1,
        ffprobe: checked_tool(&stage.path().join("ffprobe.exe"))?.1,
    };
    let version = version(&pair.tag).ok_or_else(invalid)?;
    if version <= base {
        return Err(invalid());
    }
    pair.generation = publish_verified(
        root,
        &format!("ffmpeg-{}", pair.digest),
        stage.path(),
        |dir| pair.verified(dir.to_owned(), version, base).is_ok(),
    )?;
    let _guard = pair.open(root, base)?;
    let protected = protect_secret(&serde_json::to_string(&pair)?)?;
    atomic_write(root, "ffmpeg.active", protected.as_bytes())
}

fn update_pair(client: &Client, root: &Path, base: Version) -> io::Result<bool> {
    let release: Release = serde_json::from_slice(&download(client, API, MIB)?)?;
    let (asset, _) = release.package()?;
    if version(&release.tag_name).ok_or_else(invalid)? <= base {
        return Ok(false);
    }
    let bytes = download(client, &asset.browser_download_url, asset.size)?;
    install_pair(root, base, &release, &bytes)?;
    Ok(true)
}

fn due(root: &Path) -> bool {
    !recent(root, "checked", DAY) && !recent(root, "attempted", RETRY_DELAY)
}
fn recent(root: &Path, marker: &str, interval: Duration) -> bool {
    fs::metadata(root.join(marker))
        .and_then(|m| m.modified())
        .ok()
        .and_then(|t| t.elapsed().ok())
        .is_some_and(|age| age < interval)
}

fn activate_pair(root: &Path) -> io::Result<(PathBuf, Version)> {
    let installed = std::env::current_exe()?
        .parent()
        .ok_or_else(invalid)?
        .to_owned();
    let mut base = bundled_version(&installed);
    if ACTIVE.get().is_none() {
        let mut rejected = REJECTED
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner);
        if ACTIVE.get().is_none()
            && let Some(cache) = usable_pair(root, base, &mut rejected)
        {
            let _ = ACTIVE.set(cache);
        }
    }
    if let Some(active) = ACTIVE.get() {
        base = active.version;
    }
    Ok((installed, base))
}

// Hashes both programs, about 220 MB, before the first of them runs.
pub(super) fn verified_ffmpeg_directory() -> Option<&'static Path> {
    if ACTIVE.get().is_none()
        && let Some(root) = user_root()
    {
        let _ = activate_pair(&root);
    }
    ffmpeg_directory()
}

fn run(automatic: bool, interactive: bool) -> io::Result<String> {
    let root = user_root().ok_or_else(invalid)?;
    if !interactive && (!automatic || !due(&root)) {
        // An updated pair is verified before its first use. Only without any other
        // copy must it be verified now, to make the commands that need it available.
        if audio_conversion::Engine::discover().is_none() {
            activate_pair(&root)?;
        }
        return Ok(String::new());
    }
    let (installed, mut base) = activate_pair(&root)?;
    fs::create_dir_all(&root)?;
    let lock = OpenOptions::new()
        .create(true)
        .truncate(false)
        .write(true)
        .open(root.join("update.lock"))?;
    if lock.try_lock().is_err() {
        return Ok("Inne okno Amigi aktualizuje multimedia.".into());
    }
    // A previous instance may have finished between the first check and the lock.
    // Throttle even a disconnected startup, but never block an explicit request.
    if !interactive && !due(&root) {
        return Ok(String::new());
    }
    atomic_write(&root, "attempted", b"1")?;
    // The currently loaded pair is pinned. A newer verified pair may already
    // be staged for the next process and should not be downloaded twice.
    if let Ok(staged) = saved_pair(&root, base) {
        base = staged.version;
    }
    let client = client()?;
    let mut message = String::new();
    let mut failed = false;
    if let Ok(_guard) = YT_LOCK.try_lock() {
        remove_unused(&root);
        match update_downloader(&client, &root) {
            Ok(true) => message.push_str("Pobrano yt-dlp. "),
            Ok(false) => (),
            Err(_) => {
                failed = true;
                message.push_str("Nie udało się sprawdzić lub zaktualizować yt-dlp. ");
            }
        }
    }
    let pair_result = update_pair(&client, &root, base);
    let pair_updated = matches!(pair_result, Ok(true));
    match pair_result {
        Ok(true) => message.push_str("Pobrano FFmpeg i FFprobe. "),
        Ok(false) => (),
        Err(_) => {
            failed = true;
            message.push_str("Nie udało się sprawdzić lub zaktualizować FFmpeg i FFprobe. ");
        }
    }
    let mut updated = 0;
    let mut problems = 0;
    for name in BASS {
        match update_bass(&client, &root, &installed, name) {
            Ok(true) => updated += 1,
            Ok(false) => (),
            Err(_) => problems += 1,
        }
    }
    if updated > 0 {
        message.push_str(&format!("Zaktualizowane biblioteki BASS – {updated}. "));
    }
    if updated > 0 || pair_updated {
        message.push_str("Uruchom Amigę ponownie, żeby użyć nowych wersji. ");
    }
    if problems > 0 {
        failed = true;
        message.push_str(&format!("Nie udało się sprawdzić lub zaktualizować części bibliotek BASS. Liczba błędów – {problems}. "));
    }
    if failed {
        message.push_str("Dla pominiętych składników zachowano poprzednie wersje.");
    } else {
        atomic_write(&root, "checked", b"ok")?;
    }
    if message.is_empty() {
        message = "Narzędzia multimedialne są aktualne.".into();
    }
    Ok(message)
}

pub(super) struct Worker {
    result: mpsc::Receiver<io::Result<String>>,
    interactive: bool,
}

impl AppState {
    pub(super) unsafe fn start_media_update(&mut self, interactive: bool) {
        if let Some(reason) = unavailable() {
            if interactive {
                self.notify(reason);
            }
            return;
        }
        if let Some(worker) = &mut self.media_update {
            if interactive {
                worker.interactive = true;
                self.notify("Aktualizacja multimediów jest w toku");
            }
            return;
        }
        let automatic = !self.settings.disable_media_updates;
        let (sender, result) = mpsc::channel();
        if SetTimer(self.hwnd, RESULT_TIMER, 350, None) == 0
            || std::thread::Builder::new()
                .name("amigafm-media-update".into())
                .spawn(move || {
                    let _ = sender.send(run(automatic, interactive));
                })
                .is_err()
        {
            KillTimer(self.hwnd, RESULT_TIMER);
            if interactive {
                self.notify("Nie można rozpocząć aktualizacji multimediów");
            }
            return;
        }
        self.media_update = Some(Worker {
            result,
            interactive,
        });
        if interactive {
            self.notify("Sprawdzam aktualizacje multimediów w tle");
        }
    }

    pub(super) unsafe fn finish_media_update(&mut self) {
        if IsWindowEnabled(self.hwnd) == 0 {
            return;
        }
        let Some(worker) = &self.media_update else {
            return;
        };
        let result = match worker.result.try_recv() {
            Ok(message) => message,
            Err(mpsc::TryRecvError::Empty) => return,
            Err(_) => Err(invalid()),
        };
        let interactive = worker.interactive;
        KillTimer(self.hwnd, RESULT_TIMER);
        self.media_update = None;
        if interactive {
            match result {
                Ok(message) if message.is_empty() => self.start_media_update(true),
                Ok(message) => self.notify_non_interrupting(message),
                Err(_) => self.notify_non_interrupting(
                    "Aktualizacja multimediów nie powiodła się. Zachowano działające wersje.",
                ),
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::time::SystemTime;

    fn package(bytes: &[u8]) -> Release {
        Release {
            tag_name: "9.1".into(), draft: false, prerelease: false,
            assets: vec![Asset {
                name: "ffmpeg-9.1-essentials_build.zip".into(),
                size: bytes.len() as u64,
                browser_download_url: "https://github.com/GyanD/codexffmpeg/releases/download/9.1/ffmpeg-9.1-essentials_build.zip".into(),
                digest: Some(format!("sha256:{:x}", Sha256::digest(bytes))),
            }],
        }
    }

    #[test]
    fn downloader_accepts_only_the_official_x64_release_asset() {
        let mut r = package(b"sample");
        assert!(yt_package(&r).is_err());
        let a = &mut r.assets[0];
        a.name = "yt-dlp.exe".into();
        a.browser_download_url = format!("https://github.com/yt-dlp/yt-dlp/releases/download/{}/yt-dlp.exe", r.tag_name);
        assert!(yt_package(&r).is_ok());
        r.assets[0].digest = None;
        assert!(yt_package(&r).is_err());
    }

    #[test]
    fn stable_exact_source_only() {
        let data = b"fixture";
        assert!(package(data).package().is_ok());
        let mut r = package(data);
        r.draft = true;
        assert!(r.package().is_err());
        r.draft = false;
        r.prerelease = true;
        assert!(r.package().is_err());
        r.prerelease = false;
        r.assets[0].digest = None;
        assert!(r.package().is_err());
        let mut r = package(data);
        r.assets[0].browser_download_url.push_str("?other");
        assert!(r.package().is_err());
        let mut r = package(data);
        r.assets[0].size = 257 * MIB;
        assert!(r.package().is_err());
        assert!(version("9.10") > version("9.9.9"));
        for bad in ["9", "9.1/../", "9.1-nightly", "9.1.1.1"] {
            assert!(version(bad).is_none());
        }
    }

    #[test]
    fn corrupt_download_does_not_replace_working_copy() {
        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        atomic_write(root, "ffmpeg.active", b"before").unwrap();
        assert!(install_pair(root, (9, 0, 0), &package(b"fixture"), b"changed").is_err());
        assert!(install_pair(root, (9, 0, 0), &package(b"fixture"), b"fixture").is_err());
        assert_eq!(
            read_small(&root.join("ffmpeg.active")).as_deref(),
            Some("before")
        );
        assert!(!BASS.contains(&"bass_aac") && !BASS.contains(&"bass_fx"));
        assert!(install_bass(root, "bass", 0, b"corrupt").is_err());
        assert!(!root.join("bass.version").exists());
    }

    #[test]
    fn corrupt_pair_is_verified_once_until_its_marker_changes() {
        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        let mut program = vec![0; 70];
        program[..2].copy_from_slice(b"MZ");
        program[60] = 64;
        program[64..].copy_from_slice(b"PE\0\0\x64\x86");
        let hash = format!("{:x}", Sha256::digest(&program));
        let mut pair = Pair {
            generation: 0,
            tag: "9.2".into(),
            digest: "a".repeat(64),
            ffmpeg: hash.clone(),
            ffprobe: hash,
        };
        let save = |pair: &Pair| {
            let marker = protect_secret(&serde_json::to_string(pair).unwrap()).unwrap();
            atomic_write(root, "ffmpeg.active", marker.as_bytes()).unwrap();
        };
        let dir = pair.dir(root).unwrap();
        fs::create_dir(&dir).unwrap();
        for name in ["ffmpeg.exe", "ffprobe.exe", "README.txt", "LICENSE"] {
            fs::write(dir.join(name), &program).unwrap();
        }
        save(&pair);
        let mut rejected = None;
        assert!(usable_pair(root, (9, 1, 0), &mut rejected).is_some());
        assert!(rejected.is_none());

        let mut damaged = program.clone();
        damaged.push(1);
        fs::write(dir.join("ffprobe.exe"), damaged).unwrap();
        assert!(usable_pair(root, (9, 1, 0), &mut rejected).is_none());
        fs::write(dir.join("ffprobe.exe"), &program).unwrap();
        assert!(usable_pair(root, (9, 1, 0), &mut rejected).is_none());

        // A repair publishes another generation.
        pair.generation = 1;
        fs::rename(&dir, pair.dir(root).unwrap()).unwrap();
        save(&pair);
        assert!(usable_pair(root, (9, 1, 0), &mut rejected).is_some());
    }

    #[test]
    fn unchanged_archive_is_not_downloaded_again() {
        const DATE: &str = "Fri, 16 Jan 2026 16:23:10 GMT";
        let listener = std::net::TcpListener::bind("127.0.0.1:0").unwrap();
        let url = format!("http://{}/bass24.zip", listener.local_addr().unwrap());
        let server = std::thread::spawn(move || {
            for _ in 0..2 {
                let (mut stream, _) = listener.accept().unwrap();
                let mut request = Vec::new();
                while !request.ends_with(b"\r\n\r\n") {
                    let mut byte = [0];
                    stream.read_exact(&mut byte).unwrap();
                    request.push(byte[0]);
                }
                let request = String::from_utf8(request).unwrap().to_lowercase();
                let known = format!("if-modified-since: {}\r\n", DATE.to_lowercase());
                let answer = if request.contains(&known) {
                    "HTTP/1.1 304 Not Modified\r\nConnection: close\r\n\r\n".to_owned()
                } else {
                    format!("HTTP/1.1 200 OK\r\nLast-Modified: {DATE}\r\nContent-Length: 3\r\nConnection: close\r\n\r\nzip")
                };
                stream.write_all(answer.as_bytes()).unwrap();
            }
        });
        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        let client = Client::builder().no_proxy().build().unwrap();
        assert!(seen_bass(root, "bass", 5).is_none());
        let (bytes, modified) = download_newer(&client, &url, MIB, None).unwrap().unwrap();
        assert_eq!(bytes, b"zip");
        remember_bass(root, "bass", 5, modified.unwrap().to_str().unwrap()).unwrap();
        let since = seen_bass(root, "bass", 5);
        assert!(since.is_some());
        assert!(download_newer(&client, &url, MIB, since).unwrap().is_none());
        server.join().unwrap();

        // The usable copy is older than the one compared with the archive.
        assert!(seen_bass(root, "bass", 4).is_none());
        atomic_write(root, "bass.source", b"5\nzepsuty\nzapis").unwrap();
        assert!(seen_bass(root, "bass", 5).is_none());
    }

    #[test]
    fn only_recognized_old_versions_not_in_use_are_removed() {
        use std::os::windows::io::AsRawHandle;
        use windows_sys::Win32::{Foundation::FILETIME, Storage::FileSystem::SetFileTime};
        const FILE_WRITE_ATTRIBUTES: u32 = 0x100;
        const FILE_FLAG_BACKUP_SEMANTICS: u32 = 0x0200_0000;

        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        let age = |name: &str| {
            let file = OpenOptions::new()
                .access_mode(FILE_WRITE_ATTRIBUTES)
                .custom_flags(FILE_FLAG_BACKUP_SEMANTICS)
                .open(root.join(name))
                .unwrap();
            // The year 2020.
            let time = 132_223_104_000_000_000_u64;
            let time = FILETIME {
                dwLowDateTime: time as u32,
                dwHighDateTime: (time >> 32) as u32,
            };
            assert_ne!(
                unsafe { SetFileTime(file.as_raw_handle(), &time, std::ptr::null(), &time) },
                0
            );
        };
        let make = |name: &str, files: &[&str]| {
            fs::create_dir(root.join(name)).unwrap();
            for file in files {
                fs::write(root.join(name).join(file), b"x").unwrap();
            }
            age(name);
        };
        let hash = |c: &str| c.repeat(64);
        let ffmpeg = |c: &str| format!("ffmpeg-{}", hash(c));
        let yt = |c: &str| format!("yt-dlp-{}", hash(c));

        let removed = [
            ffmpeg("a"),
            format!("{}-repair-2", ffmpeg("b")),
            "bass-1".into(),
            "bass-2-repair-1".into(),
            ".tmpAb12Cd".into(),
        ];
        make(&removed[0], PAIR_FILES);
        make(&removed[1], &["ffprobe.exe"]);
        make(&removed[2], &["bass.dll"]);
        make(&removed[3], &["bass.dll"]);
        make(&removed[4], &["ffmpeg.exe"]);

        let pinned = ffmpeg("c");
        make(&pinned, PAIR_FILES);
        let _pinned = locked(&root.join(&pinned).join("ffmpeg.exe"), MIB).unwrap();
        // A library loaded by another instance.
        let loaded = "bass-3".to_owned();
        make(&loaded, &[]);
        let dll = root.join(&loaded).join("bass.dll");
        fs::copy(Path::new(env!("CARGO_MANIFEST_DIR")).join("x64/bass.dll"), &dll).unwrap();
        age(&loaded);
        let library = unsafe { Library::new(&dll).unwrap() };
        let foreign = ffmpeg("d");
        make(&foreign, &["ffmpeg.exe", "notatki.txt"]);
        let current = format!("{}-repair-1", ffmpeg("a"));
        make(&current, PAIR_FILES);
        make("bass-2", &["bass.dll"]);
        // No marker, so nobody knows which one is in use.
        make(&yt("a"), &["yt-dlp.exe"]);
        make("bassopus-1", &["bassopus.dll"]);
        make("bass-kopia", &["bass.dll"]);
        make("ffmpeg-moje", PAIR_FILES);
        make(".tmp", &["ffmpeg.exe"]);
        let fresh = ffmpeg("e");
        fs::create_dir(root.join(&fresh)).unwrap();

        let pair = Pair {
            generation: 1,
            tag: "9.2".into(),
            digest: hash("a"),
            ffmpeg: String::new(),
            ffprobe: String::new(),
        };
        let marker = protect_secret(&serde_json::to_string(&pair).unwrap()).unwrap();
        atomic_write(root, "ffmpeg.active", marker.as_bytes()).unwrap();
        atomic_write(root, "bass.version", b"2").unwrap();
        let names = || {
            fs::read_dir(root)
                .unwrap()
                .map(|entry| entry.unwrap().file_name().into_string().unwrap())
                .collect::<std::collections::BTreeSet<_>>()
        };
        let before = names();

        // A marker changed lately protects the whole family.
        remove_unused(root);
        assert_eq!(names().len(), before.len() - 1);
        assert!(!names().contains(&removed[4]));

        age("ffmpeg.active");
        age("bass.version");
        remove_unused(root);
        let mut expected = before;
        for name in &removed {
            expected.remove(name);
        }
        assert_eq!(names(), expected);
        assert_eq!(fs::read_dir(root.join(&pinned)).unwrap().count(), 4);
        assert_eq!(fs::read_dir(root.join(&foreign)).unwrap().count(), 2);
        assert!(dll.is_file());

        drop(library);
        remove_unused(root);
        assert!(!root.join(&loaded).exists());
    }

    #[test]
    fn daily_background_check_and_settings_defaults() {
        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        assert!(due(root));
        atomic_write(root, "checked", b"ok").unwrap();
        assert!(!due(root));
        File::options()
            .write(true)
            .open(root.join("checked"))
            .unwrap()
            .set_modified(SystemTime::now() - DAY)
            .unwrap();
        assert!(due(root));
        let old: super::super::PersistedAppSettings = serde_json::from_str("{}").unwrap();
        assert!(!old.disable_media_updates);
        let saved: super::super::PersistedAppSettings =
            serde_json::from_str(r#"{"disable_media_updates":true,"check_updates_on_start":true}"#)
                .unwrap();
        assert!(saved.disable_media_updates && saved.check_updates_on_start);
    }

    #[test]
    fn repair_does_not_replace_an_invalid_generation() {
        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        let broken = root.join("sample");
        fs::create_dir(&broken).unwrap();
        fs::write(broken.join("old"), b"before").unwrap();
        let stage = tempfile::tempdir_in(root).unwrap();
        fs::write(stage.path().join("complete"), b"ok").unwrap();
        let check = |dir: &Path| dir.join("complete").is_file();
        assert_eq!(
            publish_verified(root, "sample", stage.path(), check).unwrap(),
            1
        );
        assert_eq!(fs::read(broken.join("old")).unwrap(), b"before");
        let spare = tempfile::tempdir_in(root).unwrap();
        assert_eq!(
            publish_verified(root, "sample", spare.path(), check).unwrap(),
            1
        );
        assert!(spare.path().is_dir());
    }

    #[test]
    fn failed_attempt_only_delays_the_next_automatic_check() {
        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        atomic_write(root, "attempted", b"1").unwrap();
        assert!(!due(root));
        assert!(!root.join("checked").exists());
        File::options()
            .write(true)
            .open(root.join("attempted"))
            .unwrap()
            .set_modified(SystemTime::now() - RETRY_DELAY)
            .unwrap();
        assert!(due(root));
    }

    #[test]
    fn trusted_bass_has_expected_identity() {
        let dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("x64");
        for name in BASS {
            let path = dir.join(format!("{name}.dll"));
            if path.exists() {
                assert!(verified_bass(&path, name).is_some(), "{name}");
                assert!(
                    verified_bass(&path, if *name == "bass" { "bassopus" } else { "bass" })
                        .is_none()
                );
            }
        }
        let temp = tempfile::tempdir().unwrap();
        let mut bytes = fs::read(dir.join("bass.dll")).unwrap();
        bytes[2048] ^= 1;
        let path = temp.path().join("bass.dll");
        fs::write(&path, bytes).unwrap();
        assert!(verified_bass(&path, "bass").is_none());
    }

    #[test]
    #[ignore = "Uses a local directory with the official BASS ZIPs, never plays audio"]
    fn signed_archives_activate_once_and_reject_tampering() {
        let archives = PathBuf::from(std::env::var_os("AMIGAFM_TEST_BASS_ZIPS").unwrap());
        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        for name in BASS {
            let bytes = fs::read(archives.join(format!("{name}.zip"))).unwrap();
            assert!(install_bass(root, name, 0, &bytes).unwrap(), "{name}");
            let (path, guard, version) = active_bass(root, name, 0).unwrap();
            assert!(!install_bass(root, name, 0, &bytes).unwrap());
            assert!(active_bass(root, name, version).is_none());
            drop(guard);
            fs::write(&path, b"tampered").unwrap();
            assert!(active_bass(root, name, 0).is_none());
            assert!(install_bass(root, name, 0, &bytes).unwrap());
            let (new, _, restored) = active_bass(root, name, 0).unwrap();
            assert_eq!(version, restored);
            assert_ne!(new, path);
            assert_eq!(fs::read(path).unwrap(), b"tampered");
        }
    }

    #[test]
    #[ignore = "Uses the verified Gyan 9.1 build archive in the installer cache, no playback"]
    fn verified_pair_is_atomic_and_rejects_modified_file() {
        let bytes = fs::read(std::env::var_os("AMIGAFM_TEST_FFMPEG_ZIP").unwrap()).unwrap();
        let r = package(&bytes);
        assert_eq!(
            r.package().unwrap().1,
            "b9bbbb3acece000cbeec994f856649354e52c773807841e78908374b24d658fd"
        );
        let temp = tempfile::tempdir().unwrap();
        let root = temp.path();
        let older = (9, 0, 0);
        install_pair(root, older, &r, &bytes).unwrap();
        assert!(saved_pair(root, (9, 1, 0)).is_err());
        let active = saved_pair(root, older).unwrap();
        let probe = active.dir.join("ffprobe.exe");
        assert!(fs::write(&probe, b"altered").is_err());
        drop(active);
        fs::write(&probe, b"altered").unwrap();
        assert!(saved_pair(root, older).is_err());
        install_pair(root, older, &r, &bytes).unwrap();
        let recovered = saved_pair(root, older).unwrap();
        assert_ne!(recovered.dir, probe.parent().unwrap());
        assert_eq!(fs::read(probe).unwrap(), b"altered");
    }
}

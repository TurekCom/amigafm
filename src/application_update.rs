use std::future::Future;
use std::os::windows::fs::OpenOptionsExt;
use std::sync::TryLockError;
use std::sync::mpsc::TryRecvError;

use reqwest::redirect::Policy;
use semver::Version;
use sha2::{Digest, Sha256};
use windows_sys::Win32::Foundation::ERROR_CANCELLED;
use windows_sys::Win32::Storage::FileSystem::FILE_SHARE_READ;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::IsWindowEnabled;
use windows_sys::Win32::UI::Shell::{SEE_MASK_FLAG_NO_UI, SEE_MASK_NOASYNC};
use windows_sys::Win32::UI::WindowsAndMessaging::{KillTimer, SetTimer};

use super::*;

#[cfg(test)]
mod test_fixture;

const REPOSITORY: &str = "TurekCom/amigafm";
const RELEASES_API: &str = "https://api.github.com/repos/TurekCom/amigafm/releases/latest";
const MANIFEST_FILENAME: &str = "AmigaFM-update.json";
const SETTINGS_BACKUP_FILENAME: &str = "settings.before-update.json";
const PRODUCTION_CHANNEL: &str = "stable";
const PRODUCT: &str = "amigafm";
const CURRENT_VERSION: &str = env!("CARGO_PKG_VERSION");
const MAX_METADATA: u64 = 512 * 1024;
const MAX_INSTALLER: u64 = 256 * 1024 * 1024;
const CANCEL_INTERVAL: Duration = Duration::from_millis(100);
pub(super) const RESULT_TIMER: usize = 1410;

#[derive(Debug)]
pub(super) enum Error {
    Network,
    InvalidMetadata,
    Integrity,
    File(io::Error),
    Canceled,
}

impl std::fmt::Display for Error {
    fn fmt(&self, out: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        let label = match self {
            Self::Network => "Nie można połączyć się z serwerem aktualizacji Amiga FM",
            Self::InvalidMetadata => "Wydanie ma niekompletne lub niezgodne dane aktualizacji",
            Self::Integrity => "Rozmiar lub suma SHA-256 instalatora jest niezgodna",
            Self::File(error) => {
                return write!(out, "Nie można zapisać albo odczytać instalatora. {error}");
            }
            Self::Canceled => "Anulowano aktualizację",
        };
        out.write_str(label)
    }
}

#[derive(Deserialize)]
struct GitHubRelease {
    tag_name: String,
    draft: bool,
    prerelease: bool,
    body: Option<String>,
    assets: Vec<GitHubAsset>,
}

#[derive(Deserialize)]
struct GitHubAsset {
    name: String,
    size: u64,
    browser_download_url: String,
}

#[derive(Deserialize)]
struct Manifest {
    schema: u32,
    product: String,
    channel: String,
    version: String,
    installer: String,
    size: u64,
    sha256: String,
}

pub(super) struct AvailableUpdate {
    version: Version,
    notes: Vec<String>,
    package: Package,
}

struct Package {
    name: String,
    url: Url,
    size: u64,
    sha256: String,
}

pub(super) enum CheckResult {
    Current,
    NoRelease,
    Available(AvailableUpdate),
}

pub(super) enum UpdateState {
    Checking {
        result: Receiver<Result<CheckResult, Error>>,
        interactive: bool,
    },
    Available(AvailableUpdate),
}

fn client(timeout: Duration) -> Result<reqwest::Client, Error> {
    let builder = reqwest::Client::builder()
        .user_agent(concat!("AmigaFM-Updater/", env!("CARGO_PKG_VERSION")))
        .https_only(true)
        .connect_timeout(Duration::from_secs(8))
        .timeout(timeout)
        .redirect(Policy::custom(|redirect| {
            let url = redirect.url();
            if redirect.previous().len() >= 5 || !permitted_download_host(url) {
                redirect.error("redirect outside the Amiga FM release service")
            } else {
                redirect.follow()
            }
        }));
    #[cfg(test)]
    let builder = test_fixture::configure_client(builder)?;
    builder.build().map_err(|_| Error::Network)
}

fn request(client: &reqwest::Client, url: &str) -> reqwest::RequestBuilder {
    #[cfg(test)]
    if let Some(local) = test_fixture::local_url(url) {
        return client.get(local);
    }
    client.get(url)
}

fn run_request<T>(request: impl Future<Output = Result<T, Error>>) -> Result<T, Error> {
    let runtime = tokio::runtime::Builder::new_current_thread()
        .enable_all()
        .build()
        .map_err(Error::File)?;
    let result = runtime.block_on(request);
    // Dropping the runtime synchronously could wait for an outstanding OS DNS lookup.
    runtime.shutdown_background();
    result
}

pub(super) fn permitted_download_host(url: &Url) -> bool {
    url.scheme() == "https"
        && url.port().is_none()
        && url.username().is_empty()
        && url.password().is_none()
        && matches!(
            url.host_str(),
            Some(
                "github.com"
                    | "release-assets.githubusercontent.com"
                    | "objects.githubusercontent.com"
            )
        )
}

fn asset_url(asset: &GitHubAsset, tag: &str) -> Result<Url, Error> {
    let expected = format!(
        "https://github.com/{REPOSITORY}/releases/download/{tag}/{}",
        asset.name
    );
    if asset.browser_download_url != expected {
        return Err(Error::InvalidMetadata);
    }
    Url::parse(&expected).map_err(|_| Error::InvalidMetadata)
}

async fn bounded_body(mut response: reqwest::Response, max: u64) -> Result<Vec<u8>, Error> {
    let mut buffer = Vec::new();
    while let Some(chunk) = response.chunk().await.map_err(|_| Error::Network)? {
        append_metadata(&mut buffer, &chunk, max)?;
    }
    Ok(buffer)
}

fn append_metadata(buffer: &mut Vec<u8>, chunk: &[u8], max: u64) -> Result<(), Error> {
    if (buffer.len() + chunk.len()) as u64 > max {
        return Err(Error::InvalidMetadata);
    }
    buffer.extend_from_slice(chunk);
    Ok(())
}

fn parse_release_version(release: &GitHubRelease) -> Result<Version, Error> {
    if release.draft || release.prerelease {
        return Err(Error::InvalidMetadata);
    }
    let tag = release
        .tag_name
        .strip_prefix('v')
        .ok_or(Error::InvalidMetadata)?;
    let version = Version::parse(tag).map_err(|_| Error::InvalidMetadata)?;
    if !version.pre.is_empty() || !version.build.is_empty() {
        return Err(Error::InvalidMetadata);
    }
    Ok(version)
}

fn exact_asset<'a>(release: &'a GitHubRelease, name: &str) -> Result<&'a GitHubAsset, Error> {
    let mut assets = release.assets.iter().filter(|asset| asset.name == name);
    let asset = assets.next().ok_or(Error::InvalidMetadata)?;
    if assets.next().is_some() {
        return Err(Error::InvalidMetadata);
    }
    Ok(asset)
}

fn validate_package(
    release: &GitHubRelease,
    version: &Version,
    manifest: &Manifest,
) -> Result<Package, Error> {
    let name = format!("AmigaFM-Setup-{version}.exe");
    if manifest.schema != 1
        || manifest.product != PRODUCT
        || manifest.channel != PRODUCTION_CHANNEL
        || manifest.version != version.to_string()
        || manifest.installer != name
        || !(1..=MAX_INSTALLER).contains(&manifest.size)
        || manifest.sha256.len() != 64
        || !manifest.sha256.bytes().all(|byte| byte.is_ascii_hexdigit())
    {
        return Err(Error::InvalidMetadata);
    }
    let installer = exact_asset(release, &name)?;
    if installer.size != manifest.size {
        return Err(Error::InvalidMetadata);
    }
    let url = asset_url(installer, &release.tag_name)?;
    Ok(Package {
        name,
        url,
        size: manifest.size,
        sha256: manifest.sha256.to_ascii_lowercase(),
    })
}

fn check_release() -> Result<CheckResult, Error> {
    run_request(check_release_async())
}

async fn check_release_async() -> Result<CheckResult, Error> {
    let client = client(Duration::from_secs(18))?;
    let response = request(&client, RELEASES_API)
        .header("Accept", "application/vnd.github+json")
        .send()
        .await
        .map_err(|_| Error::Network)?;
    if response.status() == StatusCode::NOT_FOUND {
        return Ok(CheckResult::NoRelease);
    }
    if !response.status().is_success() {
        return Err(Error::Network);
    }
    let payload = bounded_body(response, MAX_METADATA).await?;
    let release: GitHubRelease =
        serde_json::from_slice(&payload).map_err(|_| Error::InvalidMetadata)?;
    let version = parse_release_version(&release)?;
    let current = Version::parse(CURRENT_VERSION).map_err(|_| Error::InvalidMetadata)?;
    if version <= current {
        return Ok(CheckResult::Current);
    }
    let manifest = exact_asset(&release, MANIFEST_FILENAME)?;
    if !(1..=MAX_METADATA).contains(&manifest.size) {
        return Err(Error::InvalidMetadata);
    }
    let manifest_url = asset_url(manifest, &release.tag_name)?;
    let response = request(&client, manifest_url.as_str())
        .send()
        .await
        .and_then(reqwest::Response::error_for_status)
        .map_err(|_| Error::Network)?;
    let payload = bounded_body(response, manifest.size).await?;
    if payload.len() as u64 != manifest.size {
        return Err(Error::InvalidMetadata);
    }
    let manifest: Manifest =
        serde_json::from_slice(&payload).map_err(|_| Error::InvalidMetadata)?;
    let package = validate_package(&release, &version, &manifest)?;
    let notes = release
        .body
        .unwrap_or_default()
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty())
        .take(14)
        .map(|line| {
            line.trim_start_matches('#')
                .trim()
                .chars()
                .take(360)
                .collect()
        })
        .collect();
    Ok(CheckResult::Available(AvailableUpdate {
        version,
        notes,
        package,
    }))
}

struct StagedInstaller {
    path: PathBuf,
    keep: bool,
}

impl StagedInstaller {
    fn new(name: &str) -> Result<Self, Error> {
        let nonce = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map_err(|_| Error::InvalidMetadata)?
            .as_nanos();
        let directory =
            std::env::temp_dir().join(format!("AmigaFM-Update-{}-{nonce}", std::process::id()));
        fs::create_dir(&directory).map_err(Error::File)?;
        Ok(Self {
            path: directory.join(name),
            keep: false,
        })
    }

    fn verify_for_launch(&self, package: &Package, canceled: &AtomicBool) -> Result<fs::File, Error> {
        let mut file = fs::OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ)
            .open(&self.path)
            .map_err(Error::File)?;
        stream_verified(
            &mut file,
            &mut io::sink(),
            package,
            canceled,
            |_| {},
        )?;
        Ok(file)
    }
}

impl Drop for StagedInstaller {
    fn drop(&mut self) {
        if !self.keep {
            let _ = fs::remove_file(&self.path);
            if let Some(directory) = self.path.parent() {
                let _ = fs::remove_dir(directory);
            }
        }
    }
}

fn backup_update_settings(path: &Path) -> io::Result<()> {
    let settings = fs::read(path)?;
    settings_io::write_settings(&path.with_file_name(SETTINGS_BACKUP_FILENAME), &settings)
}

// No external task is implicitly installed. Keep real errors visible and
// leave elevation to Windows. Never ask Restart Manager to close another app.
const SETUP_MUTEX: &str = r"Local\AmigaFM.Setup.2B841B92-8F79-4D12-93FA-9D08F334D4D6";

fn installer_args(pid: u32) -> String {
    format!(r#"/SP- /VERYSILENT /NORESTART /NOCLOSEAPPLICATIONS /NORESTARTAPPLICATIONS /MERGETASKS="!ext4driver" /AMIGAPID={pid}"#)
}

fn setup_running() -> bool {
    use windows_sys::Win32::Foundation::{CloseHandle, ERROR_ACCESS_DENIED};
    use windows_sys::Win32::System::Threading::{OpenMutexW, SYNCHRONIZATION_SYNCHRONIZE};
    unsafe {
        let handle = OpenMutexW(SYNCHRONIZATION_SYNCHRONIZE, 0, wide(SETUP_MUTEX).as_ptr());
        if handle.is_null() {
            return io::Error::last_os_error().raw_os_error() == Some(ERROR_ACCESS_DENIED as i32);
        }
        CloseHandle(handle);
        true
    }
}

fn needs_confirmation(retry: bool, webdav: bool) -> bool {
    retry || webdav
}

unsafe fn launch_installer(owner: HWND, path: &Path) -> io::Result<()> {
    #[cfg(test)]
    let verb = test_fixture::installer_verb(path)?;
    #[cfg(not(test))]
    let verb = "runas";
    let _com = ComApartment::new()?;
    let verb = wide(verb);
    if setup_running() {
        return Err(io::Error::other("Instalator Amiga FM już działa. Zakończ poprzednią instalację."));
    }
    let file = path_wide(path);
    let params = wide(&installer_args(std::process::id()));
    let mut execute_info = SHELLEXECUTEINFOW {
        cbSize: std::mem::size_of::<SHELLEXECUTEINFOW>() as u32,
        fMask: SEE_MASK_FLAG_NO_UI | SEE_MASK_NOASYNC,
        hwnd: owner,
        lpVerb: verb.as_ptr(),
        lpFile: file.as_ptr(),
        lpParameters: params.as_ptr(),
        nShow: SW_SHOW,
        ..std::mem::zeroed()
    };
    let previous_focus = GetFocus();
    EnableWindow(owner, 0);
    let result = if ShellExecuteExW(&mut execute_info) == 0 {
        Err(io::Error::last_os_error())
    } else {
        Ok(())
    };
    EnableWindow(owner, 1);
    if result.is_err() && !previous_focus.is_null() {
        SetFocus(previous_focus);
    }
    result
}

fn check_canceled(canceled: &AtomicBool) -> Result<(), Error> {
    if canceled.load(Ordering::Acquire) {
        Err(Error::Canceled)
    } else {
        Ok(())
    }
}

async fn while_not_canceled<T>(
    canceled: &AtomicBool,
    request: impl Future<Output = T>,
) -> Result<T, Error> {
    let mut request = std::pin::pin!(request);
    loop {
        check_canceled(canceled)?;
        if let Ok(result) = tokio::time::timeout(CANCEL_INTERVAL, request.as_mut()).await {
            check_canceled(canceled)?;
            return Ok(result);
        }
    }
}

#[derive(Default)]
struct DownloadedContent {
    hash: Sha256,
    size: u64,
}

impl DownloadedContent {
    fn write(
        &mut self,
        mut destination: impl Write,
        bytes: &[u8],
        package: &Package,
    ) -> Result<u64, Error> {
        self.size += bytes.len() as u64;
        if self.size > package.size {
            return Err(Error::Integrity);
        }
        self.hash.update(bytes);
        destination.write_all(bytes).map_err(Error::File)?;
        Ok(self.size)
    }

    fn verify(self, package: &Package) -> Result<(), Error> {
        if self.size != package.size || format!("{:x}", self.hash.finalize()) != package.sha256 {
            return Err(Error::Integrity);
        }
        Ok(())
    }
}

fn stream_verified(
    mut source: impl Read,
    mut destination: impl Write,
    package: &Package,
    canceled: &AtomicBool,
    mut on_progress: impl FnMut(u64),
) -> Result<(), Error> {
    let mut content = DownloadedContent::default();
    let mut buffer = [0u8; 64 * 1024];
    loop {
        check_canceled(canceled)?;
        let count = source.read(&mut buffer).map_err(Error::File)?;
        if count == 0 {
            break;
        }
        check_canceled(canceled)?;
        on_progress(content.write(&mut destination, &buffer[..count], package)?);
    }
    check_canceled(canceled)?;
    content.verify(package)
}

fn download(
    package: &Package,
    canceled: &AtomicBool,
    on_progress: impl FnMut(u64),
) -> Result<StagedInstaller, Error> {
    run_request(download_async(package, canceled, on_progress))
}

async fn download_async(
    package: &Package,
    canceled: &AtomicBool,
    mut on_progress: impl FnMut(u64),
) -> Result<StagedInstaller, Error> {
    let client = client(Duration::from_secs(300))?;
    let pending = request(&client, package.url.as_str()).send();
    let mut response = while_not_canceled(canceled, pending)
        .await?
        .and_then(reqwest::Response::error_for_status)
        .map_err(|_| Error::Network)?;
    if response
        .content_length()
        .is_some_and(|size| size != package.size)
    {
        return Err(Error::Integrity);
    }
    let installer = StagedInstaller::new(&package.name)?;
    let mut file = fs::OpenOptions::new()
        .write(true)
        .create_new(true)
        .open(&installer.path)
        .map_err(Error::File)?;
    let mut content = DownloadedContent::default();
    while let Some(chunk) = while_not_canceled(canceled, response.chunk())
        .await?
        .map_err(|_| Error::Network)?
    {
        on_progress(content.write(&mut file, &chunk, package)?);
    }
    content.verify(package)?;
    file.sync_all().map_err(Error::File)?;
    drop(file);
    check_canceled(canceled)?;
    Ok(installer)
}

impl AppState {
    pub(super) unsafe fn start_update_check(&mut self, interactive: bool) {
        if let Some(UpdateState::Checking {
            interactive: pending,
            ..
        }) = &mut self.update
        {
            if interactive {
                *pending = true;
                self.notify("Sprawdzanie aktualizacji jest w toku");
            }
            return;
        }
        if let Some(UpdateState::Available(update)) = self.update.take() {
            self.present_update(update);
            return;
        }
        let (sender, receiver) = mpsc::channel();
        let hwnd = self.hwnd as usize;
        match thread::Builder::new()
            .name("amigafm-update-check".into())
            .spawn(move || {
                let _ = sender.send(check_release());
                unsafe {
                    PostMessageW(hwnd as HWND, WM_UPDATE_EVENT, 0, 0);
                }
            }) {
            Ok(_) => {
                self.update = Some(UpdateState::Checking {
                    result: receiver,
                    interactive,
                });
                if interactive {
                    self.notify("Sprawdzam aktualizacje Amiga FM");
                }
            }
            Err(error) if interactive => self.report_error(format!(
                "Nie udało się rozpocząć sprawdzania aktualizacji. {error}"
            )),
            Err(_) => {}
        }
    }

    pub(super) unsafe fn process_update_result(&mut self) {
        if IsWindowEnabled(self.hwnd) == 0 {
            SetTimer(self.hwnd, RESULT_TIMER, 400, None);
            return;
        }
        KillTimer(self.hwnd, RESULT_TIMER);
        let Some(UpdateState::Checking {
            result,
            interactive,
        }) = self.update.as_ref()
        else {
            return;
        };
        let interactive = *interactive;
        let result = match result.try_recv() {
            Ok(result) => result,
            Err(TryRecvError::Disconnected) => Err(Error::Network),
            Err(TryRecvError::Empty) => return,
        };
        self.update = None;
        match result {
            Ok(CheckResult::Available(update)) if interactive => self.present_update(update),
            Ok(CheckResult::Available(update)) => {
                self.notify_non_interrupting(format!(
                    "Dostępna aktualizacja Amiga FM {}. Wybierz Sprawdź aktualizację w menu Pomoc.",
                    update.version
                ));
                self.update = Some(UpdateState::Available(update));
            }
            Ok(CheckResult::Current) if interactive => {
                show_info_prompt(
                    self.hwnd,
                    "Aktualizacja Amiga FM",
                    vec![
                        format!("Amiga FM {CURRENT_VERSION} jest aktualny."),
                        "F11 sprawdza oficjalne wydania Amiga FM. Instalator aktualizuje również FFmpeg, FFprobe i Pandoc.".to_string(),
                    ],
                    Some(&self.nvda),
                );
            }
            Ok(CheckResult::NoRelease) if interactive => {
                show_info_prompt(
                    self.hwnd,
                    "Aktualizacja Amiga FM",
                    vec![
                        "Nie znaleziono wydania w kanale aktualizacji.".to_string(),
                        format!("Bieżąca wersja {CURRENT_VERSION}."),
                    ],
                    Some(&self.nvda),
                );
            }
            Err(error) if interactive => self.report_error(error.to_string()),
            _ => {}
        }
    }

    unsafe fn present_update(&mut self, update: AvailableUpdate) {
        let mut lines = vec![
            format!(
                "Bieżąca wersja {CURRENT_VERSION}. Dostępna wersja {}.",
                update.version
            ),
            "Co nowego".to_string(),
        ];
        if update.notes.is_empty() {
            lines.push("Wydanie bez opisu zmian.".to_string());
        } else {
            lines.extend(update.notes);
        }
        if setup_running() {
            self.report_error("Instalator Amiga FM już działa. Zakończ poprzednią instalację.");
            return;
        }
        lines.push(format!("Po pobraniu Amiga FM sprawdzi instalator, zapisze kopię ustawień w {SETTINGS_BACKUP_FILENAME} i zamknie program. Aktualizacja w tle pominie opcjonalny sterownik. Windows może poprosić o zgodę. Po instalacji otwórz program ponownie."));
        if !offer(self.hwnd, &self.nvda, lines, "&Pobierz i zainstaluj") {
            return;
        }
        let package = Arc::new(update.package);
        let prepared = Arc::new(Mutex::new(None));
        let worker_package = package.clone();
        let worker_prepared = prepared.clone();
        let outcome = run_progress_dialog(
            self.hwnd,
            "Pobieranie aktualizacji Amiga FM",
            vec![format!("Pobieranie wersji {}.", update.version)],
            Some(&self.nvda),
            ProgressDialogOptions {
                auto_close_on_success: true,
                ..ProgressDialogOptions::default()
            },
            move |hwnd, sender, canceled, conflicts| {
                let total = ItemCounts {
                    bytes: worker_package.size,
                    files: 1,
                    directories: 0,
                };
                let mut progress = ProgressReporter::new(
                    sender,
                    hwnd,
                    canceled.clone(),
                    "Pobieranie aktualizacji",
                    total,
                    conflicts,
                );
                let outcome = download(&worker_package, &canceled, |bytes| {
                    progress.set_processed(
                        ItemCounts {
                            bytes,
                            ..ItemCounts::default()
                        },
                        "Pobieram i sprawdzam instalator",
                        None,
                        None,
                    );
                }).and_then(|installer| {
                    // Verify on this worker. Keep the read lock across retries and
                    // the call to ShellExecute, closing it before temporary cleanup.
                    let lock = installer.verify_for_launch(&worker_package, &canceled)?;
                    check_canceled(&canceled)?;
                    Ok((lock, installer))
                });
                match outcome {
                    Ok(installer) => {
                        *worker_prepared
                            .lock()
                            .unwrap_or_else(std::sync::PoisonError::into_inner) = Some(installer);
                        progress.set_processed(total, "Instalator sprawdzony", None, None);
                        progress.finish(
                            "Instalator sprawdzony",
                            "Pobrano i sprawdzono instalator".into(),
                            WorkerOutcome::Success,
                        );
                    }
                    Err(_) if canceled.load(Ordering::Acquire) => {
                        progress.finish(
                            "Pobieranie anulowane",
                            "Pobieranie anulowane".into(),
                            WorkerOutcome::Canceled,
                        );
                    }
                    Err(error) => {
                        let error = error.to_string();
                        progress.finish(
                            "Pobieranie przerwane",
                            error.clone(),
                            WorkerOutcome::Error(error),
                        );
                    }
                }
            },
        );
        match outcome {
            Ok(WorkerOutcome::Success) => {}
            Ok(WorkerOutcome::Canceled) => return,
            Ok(WorkerOutcome::Error(error)) => {
                self.report_error(error);
                return;
            }
            Err(error) => {
                self.report_error(error);
                return;
            }
        }
        let Some(verified) = prepared
            .lock()
            .unwrap_or_else(std::sync::PoisonError::into_inner)
            .take()
        else {
            return;
        };
        let mut installer = verified.1;
        let file = verified.0;
        let mut message = format!("Sprawdzono pobrany instalator wersji {}.", update.version);
        let mut accept = "&Uruchom instalator";
        let mut retry = false;
        loop {
            let mut lines = vec![
                message,
                format!("Przed instalacją Amiga FM zapisze {SETTINGS_BACKUP_FILENAME} w folderze ustawień."),
                "Amiga FM zamknie się po uruchomieniu instalatora.".to_string(),
            ];
            let webdav = self.remote_edits.has_open_copies();
            if webdav {
                lines.push("Są otwarte kopie robocze WebDAV. Zapisz i zamknij dokumenty w edytorach przed aktualizacją.".to_string());
                lines.push("Zmiany zapisane lokalnie zostaną w kopiach roboczych. Po aktualizacji otwórz oryginał na serwerze, aby wznowić synchronizację.".to_string());
            }
            if needs_confirmation(retry, webdav) && !offer(self.hwnd, &self.nvda, lines, accept) {
                return;
            }
            retry = true;
            if IsWindowEnabled(self.hwnd) == 0 {
                self.report_error("Zakończ trwającą operację przed uruchomieniem aktualizacji");
                return;
            }
            let sync_gate = self.remote_edits.sync_gate();
            let _pause_sync = match sync_gate.try_write() {
                Ok(guard) => guard,
                Err(TryLockError::WouldBlock) => {
                    message = "Trwa synchronizacja dokumentu WebDAV. Poczekaj na jej zakończenie. Możesz ponowić próbę bez ponownego pobierania.".to_string();
                    accept = "Ponów &uruchomienie";
                    continue;
                }
                Err(TryLockError::Poisoned(_)) => {
                    self.report_error("Nie można bezpiecznie zakończyć synchronizacji WebDAV przed aktualizacją");
                    return;
                }
            };
            if let Err(error) = self.save_settings().and_then(|_| backup_update_settings(&settings_file_path())) {
                message = format!("Nie udało się zapisać ustawień lub ich kopii. {error}. Możesz ponowić próbę bez ponownego pobierania.");
                accept = "Ponów &uruchomienie";
                continue;
            }
            let result = launch_installer(self.hwnd, &installer.path);
            match result {
                Ok(()) => {
                    installer.keep = true;
                    drop(file);
                    self.remote_edits.stop();
                    DestroyWindow(self.hwnd);
                    return;
                }
                Err(error) => {
                    message = if error.raw_os_error() == Some(ERROR_CANCELLED as i32) {
                        "Anulowano uruchomienie instalatora w Windows.".to_string()
                    } else {
                        format!("Windows nie uruchomił instalatora aktualizacji. {error}")
                    };
                    message.push_str(" Możesz ponowić próbę bez ponownego pobierania.");
                    accept = "Ponów &uruchomienie";
                }
            }
        }
    }
}

unsafe fn offer(
    owner: HWND,
    nvda: &NvdaController,
    lines: Vec<String>,
    accept: &'static str,
) -> bool {
    show_choice_prompt(
        owner,
        "Aktualizacja Amiga FM",
        lines,
        vec![
            DialogButton {
                id: ID_DIALOG_OK,
                label: accept,
                is_default: false,
            },
            DialogButton {
                id: ID_DIALOG_CANCEL,
                label: "&Anuluj",
                is_default: true,
            },
        ],
        Some(nvda),
    ) == ID_DIALOG_OK
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn background_update_is_opt_in_and_does_not_close_other_apps() {
        let args = installer_args(42);
        let switches: Vec<_> = args.split_whitespace().collect();
        for arg in ["/SP-", "/VERYSILENT", "/NORESTART", "/NOCLOSEAPPLICATIONS",
            "/NORESTARTAPPLICATIONS", r#"/MERGETASKS="!ext4driver""#, "/AMIGAPID=42"] {
            assert!(switches.contains(&arg));
        }
        assert_eq!(switches.len(), 7);
        let setup = include_str!("../installer/amigafm.iss");
        assert!(setup.contains(&format!("SetupMutex={SETUP_MUTEX}")));
        assert!(setup.contains("not WizardSilent"));
        assert!(setup.contains("CloseApplications=no"));
        assert!(setup.contains("{param:AMIGAPID|0}"));
        assert!(!needs_confirmation(false, false));
        assert!(needs_confirmation(true, false));
        assert!(needs_confirmation(false, true));
    }

    #[test]
    fn update_backup_copies_exact_settings_and_preserves_previous_snapshot_on_failed_read() {
        let directory = unique_temp_file_path("AmigaFmTests", "update-settings").unwrap();
        fs::create_dir(&directory).unwrap();
        let path = directory.join("settings.json");
        let backup = directory.join(SETTINGS_BACKUP_FILENAME);
        let old_contents = "{\"panel\":\"Żółć\"}\n".as_bytes();
        let current_contents = b"{\"panel\":\"new\"}\r\n";
        fs::write(&path, old_contents).unwrap();
        backup_update_settings(&path).unwrap();
        assert_eq!(fs::read(&backup).unwrap(), old_contents);
        fs::remove_file(&path).unwrap();
        assert!(backup_update_settings(&path).is_err());
        assert_eq!(fs::read(&backup).unwrap(), old_contents);
        fs::write(&path, current_contents).unwrap();
        backup_update_settings(&path).unwrap();
        assert_eq!(fs::read(&backup).unwrap(), current_contents);
        assert_eq!(fs::read_dir(&directory).unwrap().count(), 2);
        fs::remove_file(path).unwrap();
        fs::remove_file(backup).unwrap();
        fs::remove_dir(directory).unwrap();
    }

    fn release() -> GitHubRelease {
        GitHubRelease {
            tag_name: "v0.2.0".into(), draft: false, prerelease: false, body: None,
            assets: vec![GitHubAsset {
                name: "AmigaFM-Setup-0.2.0.exe".into(), size: 3,
                browser_download_url: "https://github.com/TurekCom/amigafm/releases/download/v0.2.0/AmigaFM-Setup-0.2.0.exe".into(),
            }],
        }
    }

    fn manifest() -> Manifest {
        Manifest {
            schema: 1,
            product: PRODUCT.into(),
            channel: PRODUCTION_CHANNEL.into(),
            version: "0.2.0".into(),
            installer: "AmigaFM-Setup-0.2.0.exe".into(),
            size: 3,
            sha256: format!("{:x}", Sha256::digest(b"abc")),
        }
    }

    #[test]
    fn accepts_the_expected_product_version_channel_and_repository_only() {
        let mut release = release();
        let version = parse_release_version(&release).unwrap();
        let mut manifest = manifest();
        assert!(validate_package(&release, &version, &manifest).is_ok());
        manifest.channel = "test".into();
        assert!(matches!(
            validate_package(&release, &version, &manifest),
            Err(Error::InvalidMetadata)
        ));
        manifest.channel = "stable".into();
        release.assets[0].browser_download_url =
            "https://github.com/other/amigafm/releases/fake.exe".into();
        assert!(matches!(
            validate_package(&release, &version, &manifest),
            Err(Error::InvalidMetadata)
        ));
        release.prerelease = true;
        assert!(parse_release_version(&release).is_err());
    }

    #[test]
    fn rejects_a_corrupt_truncated_or_oversized_download_and_obeys_cancellation() {
        let release = release();
        let package = validate_package(
            &release,
            &parse_release_version(&release).unwrap(),
            &manifest(),
        )
        .unwrap();
        let cancel = AtomicBool::new(false);
        let mut output = Vec::new();
        stream_verified(&b"abc"[..], &mut output, &package, &cancel, |_| {}).unwrap();
        assert_eq!(output, b"abc");
        for bytes in [&b"abz"[..], &b"ab"[..], &b"abcd"[..]] {
            assert!(matches!(
                stream_verified(bytes, io::sink(), &package, &cancel, |_| {}),
                Err(Error::Integrity)
            ));
        }
        cancel.store(true, Ordering::Release);
        assert!(matches!(
            stream_verified(&b"abc"[..], io::sink(), &package, &cancel, |_| {}),
            Err(Error::Canceled)
        ));
    }

    #[test]
    fn installer_verification_holds_lock_until_launch_and_honors_cancel() {
        let r = release();
        let package = validate_package(&r, &parse_release_version(&r).unwrap(), &manifest()).unwrap();
        let installer = StagedInstaller::new("test-installer.exe").unwrap();
        fs::write(&installer.path, b"abc").unwrap();
        let cancel = AtomicBool::new(false);
        let lock = installer.verify_for_launch(&package, &cancel).unwrap();
        assert!(fs::OpenOptions::new().write(true).open(&installer.path).is_err());
        drop(lock);
        fs::write(&installer.path, b"abx").unwrap();
        assert!(matches!(installer.verify_for_launch(&package, &cancel), Err(Error::Integrity)));
        cancel.store(true, Ordering::Release);
        assert!(matches!(installer.verify_for_launch(&package, &cancel), Err(Error::Canceled)));
    }

    #[test]
    fn cancels_a_pending_download_without_waiting_for_more_data() {
        let canceled = AtomicBool::new(false);
        thread::scope(|scope| {
            scope.spawn(|| {
                thread::sleep(Duration::from_millis(150));
                canceled.store(true, Ordering::Release);
            });
            let result = run_request(async {
                tokio::time::timeout(
                    Duration::from_secs(2),
                    while_not_canceled(&canceled, std::future::pending::<()>()),
                )
                .await
                .expect("anulowanie nie może czekać na odpowiedź serwera")
            });
            assert!(matches!(result, Err(Error::Canceled)));
        });
    }

    #[test]
    fn metadata_and_redirects_have_explicit_bounds() {
        let mut buffer = b"ab".to_vec();
        append_metadata(&mut buffer, b"c", 3).unwrap();
        assert!(matches!(
            append_metadata(&mut buffer, b"d", 3),
            Err(Error::InvalidMetadata)
        ));
        assert_eq!(buffer, b"abc");
        for bad in [
            "http://github.com/",
            "https://example.com/",
            "https://github.com:8001/",
            "https://user@github.com/",
        ] {
            assert!(!permitted_download_host(&Url::parse(bad).unwrap()));
        }
        assert!(permitted_download_host(
            &Url::parse("https://release-assets.githubusercontent.com/file").unwrap()
        ));
    }
}

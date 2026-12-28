mod publish;

use crate::transfer_io::LocalPathState;
use crate::{
    HttpResponse, HttpSession, ItemCounts, NetworkProtocol, NetworkResource, ProgressReporter,
    confirm_webdav_change, ensure_http_success, file_apps, reqwest_error_to_io, settings_file_path,
    settings_io,
};
use reqwest::Method;
use reqwest::StatusCode;
use reqwest::header::{ACCEPT_ENCODING, CACHE_CONTROL, ETAG, IF_MATCH};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use std::collections::HashMap;
use std::fs::{self, File, OpenOptions};
use std::io::{self, Read, Write};
use std::os::windows::fs::OpenOptionsExt;
use std::path::{Path, PathBuf};
use std::sync::{Arc, RwLock, mpsc::{self, Receiver, RecvTimeoutError, Sender, TryRecvError}};
use std::time::{Duration, Instant};
use url::Url;
use windows_sys::Win32::Storage::FileSystem::{FILE_SHARE_DELETE, FILE_SHARE_READ};

const POLL: Duration = Duration::from_millis(650);
const RETRY: Duration = Duration::from_secs(30);
const STATE: &str = "session.json";
const DOWNLOAD: &str = "download.tmp";
const SAVE: &str = "upload.data";
pub(super) const COPIES_LABEL: &str = "Kopie robocze WebDAV";
pub(super) const COPIES_HELP: &str = "Pokaż zachowane pliki z edycji WebDAV. Strzałki wybierają kopię, Enter pokazuje ją w panelu, a Escape zamyka listę. Przy konflikcie Alt+B otwiera zapis pod osobną nazwą, jeśli nadal jest zapisane właściwe połączenie";
pub(super) const SAVE_BOTH_BUTTON: &str = "Zapisz o&bie kopie…";

pub(super) fn supports(resource: &NetworkResource, path: &Path) -> bool {
    if resource.protocol != NetworkProtocol::WebDav {
        return false;
    }
    let Ok(url) = crate::normalize_http_base_url(resource) else {
        return false;
    };
    let secure =
        url.scheme() == "https" || (url.scheme() == "http" && url.host_str() == Some("127.0.0.1"));
    secure
        && path
            .extension()
            .and_then(|item| item.to_str())
            .is_some_and(|ext| {
                matches!(
                    ext.to_ascii_lowercase().as_str(),
                    "txt"
                        | "md"
                        | "markdown"
                        | "rst"
                        | "csv"
                        | "tsv"
                        | "log"
                        | "json"
                        | "toml"
                        | "xml"
                        | "yaml"
                        | "yml"
                        | "rtf"
                        | "doc"
                        | "docx"
                        | "odt"
                        | "ods"
                        | "odp"
                        | "xls"
                        | "xlsx"
                        | "ppt"
                        | "pptx"
                )
            })
}

pub(super) fn key(resource: &NetworkResource, path: &Path) -> io::Result<String> {
    let base = crate::normalize_http_base_url(resource)?;
    let mut hash = Sha256::new();
    for item in [base.as_str(), crate::remote_shell_path(path).as_str()] {
        hash.update(item.as_bytes());
        hash.update([0]);
    }
    if !resource.anonymous {
        hash.update(resource.username.trim().as_bytes());
    }
    Ok(format!("{:x}", hash.finalize()))
}

fn workspaces() -> PathBuf {
    let base = std::env::var_os("LOCALAPPDATA")
        .map(PathBuf::from)
        .unwrap_or_else(|| {
            settings_file_path()
                .parent()
                .and_then(Path::parent)
                .unwrap_or_else(|| Path::new("."))
                .to_path_buf()
        });
    base.join("AmigaFmNative").join("WebDAV")
}

pub(super) fn is_saved(key: &str) -> bool {
    workspaces().join(key).join(STATE).is_file()
}

struct WorkingCopy {
    label: String,
    document: PathBuf,
    origin: Option<(NetworkResource, PathBuf)>,
}

fn copies(directory: &Path, profiles: &[&NetworkResource]) -> io::Result<Vec<WorkingCopy>> {
    let entries = match fs::read_dir(directory) {
        Ok(entries) => entries,
        Err(error) if error.kind() == io::ErrorKind::NotFound => return Ok(Vec::new()),
        Err(error) => return Err(error),
    };
    let mut copies = entries
        .filter_map(Result::ok)
        .filter_map(|entry| {
            if !entry.file_type().ok()?.is_dir() {
                return None;
            }
            let root = entry.path();
            let journal: Journal =
                serde_json::from_slice(&fs::read(root.join(STATE)).ok()?).ok()?;
            if file_apps::validate_filename(&journal.source.file_name).is_err() {
                return None;
            }
            let document = root.join("Dokument").join(&journal.source.file_name);
            LocalPathState::regular_file(&document).ok()??;
            let status = if journal.conflict {
                "Konflikt wersji"
            } else if journal.pending.is_some() {
                "Zapis czeka na wysłanie"
            } else if journal.original.tag.is_none() {
                "Zmiany pozostają lokalnie"
            } else {
                "Kopia robocza"
            };
            let original = journal.source.original_path();
            let origin = journal
                .conflict
                .then(|| {
                    // A copy set aside after a conflict has a number after the key.
                    let expected = root.file_name()?.to_str()?.split('-').next()?;
                    let resource = profiles.iter().copied().find(|resource| {
                        supports(resource, &original)
                            && key(resource, &original).is_ok_and(|value| value == expected)
                    })?;
                    Some((resource.clone(), original))
                })
                .flatten();
            let mut label = format!(
                "{} – {status}. Serwer: {}. Folder: {}",
                journal.source.file_name, journal.source.server, journal.source.folder
            );
            if journal.conflict && origin.is_none() {
                label.push_str(". Brak zapisanego połączenia do wysłania kopii");
            }
            Some(WorkingCopy {
                label,
                document,
                origin,
            })
        })
        .collect::<Vec<_>>();
    copies.sort_by_cached_key(|copy| copy.label.to_lowercase());
    Ok(copies)
}

enum CopyChoice {
    Local,
    Server,
    Cancel,
}

impl crate::AppState {
    /// Compares an existing working copy with the server before it is opened.
    pub(super) unsafe fn settle_webdav_copy(&mut self, key: &str, name: &str) -> bool {
        let mut take_server = false;
        loop {
            let Some(answer) = self.remote_edits.ask(key, take_server) else {
                self.report_error(format!("Nie można sprawdzić kopii roboczej pliku {name}"));
                return false;
            };
            let result = crate::run_read_only_worker(
                self.hwnd,
                "Sprawdzanie dokumentu na serwerze",
                vec![format!("Porównywanie pliku {name} z wersją na serwerze.")],
                &self.nvda,
                move |_| {
                    answer
                        .recv()
                        .unwrap_or_else(|_| Err(io::Error::other("Nie udało się dokończyć sprawdzania")))
                },
            );
            let freshness = match result {
                Ok(Some(Ok(freshness))) => freshness,
                Ok(None) => return false,
                Ok(Some(Err(error))) | Err(error) => {
                    self.report_error(format!("Nie można sprawdzić pliku {name}. {error}"));
                    return false;
                }
            };
            match freshness {
                Freshness::Current => return true,
                Freshness::Updated => {
                    self.notify_non_interrupting(format!("Pobrano aktualną wersję z serwera: {name}"));
                    return true;
                }
                other => match self.ask_about_webdav_copy(&other, name) {
                    CopyChoice::Local => return true,
                    CopyChoice::Server => take_server = true,
                    CopyChoice::Cancel => {
                        self.notify("anulowano");
                        return false;
                    }
                },
            }
        }
    }

    unsafe fn ask_about_webdav_copy(&self, freshness: &Freshness, name: &str) -> CopyChoice {
        use crate::{DialogButton, ID_DIALOG_CANCEL, ID_DIALOG_NO, ID_DIALOG_YES};
        let (lines, server) = question(freshness, name);
        let mut buttons = vec![DialogButton {
            id: ID_DIALOG_YES,
            label: "Otwórz &kopię lokalną",
            is_default: true,
        }];
        if server {
            buttons.push(DialogButton {
                id: ID_DIALOG_NO,
                label: "Otwórz wersję z &serwera",
                is_default: false,
            });
        }
        buttons.push(DialogButton {
            id: ID_DIALOG_CANCEL,
            label: "&Anuluj",
            is_default: false,
        });
        match crate::show_choice_prompt(self.hwnd, "Dokument WebDAV", lines, buttons, Some(&self.nvda)) {
            ID_DIALOG_YES => CopyChoice::Local,
            ID_DIALOG_NO => CopyChoice::Server,
            _ => CopyChoice::Cancel,
        }
    }

    pub(super) unsafe fn show_webdav_copies(&mut self, panel: usize) {
        use crate::command_picker::{Entry, Mode, Target};
        let profiles = self
            .settings
            .network_resources
            .iter()
            .chain(
                self.panels
                    .iter()
                    .filter_map(|panel| match &panel.location {
                        crate::PanelLocation::Remote(location) => Some(&location.resource),
                        _ => None,
                    }),
            )
            .collect::<Vec<_>>();
        let copies = match copies(&workspaces(), &profiles) {
            Ok(copies) => copies,
            Err(error) => {
                self.report_error(error);
                return;
            }
        };
        if copies.is_empty() {
            self.notify("Brak zachowanych kopii roboczych WebDAV");
            return;
        }
        let rows = copies
            .iter()
            .enumerate()
            .map(|(index, copy)| Entry {
                target: Target::WebDavCopy {
                    index,
                    can_save: copy.origin.is_some(),
                },
                label: copy.label.clone(),
                search_name: Some(crate::display_name(&copy.document)),
            })
            .collect::<Vec<_>>();
        let mut preferred = None;
        loop {
            match crate::command_picker::show_at(
                self.hwnd,
                Mode::WebDavCopies,
                &rows,
                preferred,
                &self.nvda,
            ) {
                Ok(Some(Target::WebDavCopy { index, .. })) => {
                    let document = &copies[index].document;
                    let Some(folder) = document.parent().filter(|_| document.is_file()) else {
                        self.notify("Kopia robocza jest niedostępna");
                        return;
                    };
                    self.open_local_location(panel, folder.to_owned(), Some(document.clone()));
                    return;
                }
                Ok(Some(Target::SaveWebDavCopy(index))) => {
                    self.save_webdav_copy(&copies[index]);
                    preferred = Some(rows[index].target);
                }
                Ok(_) => return,
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            }
        }
    }

    unsafe fn save_webdav_copy(&mut self, copy: &WorkingCopy) {
        use crate::{
            InputDialogLabels, WorkerOutcome, run_simple_worker_dialog,
            show_input_dialog_with_labels,
        };
        use std::sync::Arc;
        use std::sync::atomic::{AtomicBool, Ordering};
        let Some((resource, original)) = &copy.origin else {
            return;
        };
        let mut name = publish::suggested_name(original);
        while let Some(input) = show_input_dialog_with_labels(
            self.hwnd,
            InputDialogLabels {
                title: "Zapisz obie kopie",
                field: "Nazwa własnej kopii na serwerze",
                instructions: Some(
                    "Podaj osobną nazwę w folderze oryginału. Istniejące pliki pozostaną bez zmian.",
                ),
                accept: "&Zapisz",
                cancel: "&Anuluj",
            },
            &name,
            Some(&self.nvda),
        ) {
            name = input;
            let destination = match publish::copy_path(original, &name) {
                Ok(path) => path,
                Err(error) => {
                    self.report_error(error);
                    continue;
                }
            };
            let new_name = crate::display_name(&destination);
            let original = original.clone();
            let document = copy.document.clone();
            let resource = resource.clone();
            let name_clash = Arc::new(AtomicBool::new(false));
            let worker_clash = name_clash.clone();
            let outcome = run_simple_worker_dialog(
                self.hwnd,
                "Zapisywanie osobnej kopii WebDAV",
                vec![format!(
                    "Zapisywanie osobnej kopii {}.",
                    crate::remote_shell_path(&destination)
                )],
                Some(&self.nvda),
                move |cancel| {
                    let result =
                        publish::save_copy(resource, &original, &destination, &document, cancel);
                    worker_clash.store(
                        result
                            .as_ref()
                            .is_err_and(|error| error.kind() == io::ErrorKind::AlreadyExists),
                        Ordering::Relaxed,
                    );
                    result
                },
                None,
            );
            match outcome {
                Ok(WorkerOutcome::Success) => {
                    self.notify_non_interrupting(format!(
                        "Zapisano osobną kopię na serwerze: {new_name}"
                    ));
                    return;
                }
                Ok(WorkerOutcome::Error(_)) if name_clash.load(Ordering::Relaxed) => continue,
                Ok(_) => return,
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            }
        }
    }
}

#[derive(Clone, Serialize, Deserialize)]
struct SourceLabel {
    file_name: String,
    server: String,
    folder: String,
}

impl SourceLabel {
    fn original_path(&self) -> PathBuf {
        crate::remote_child_path(Path::new(&self.folder), &self.file_name)
    }
}

#[derive(Serialize, Deserialize)]
struct Revision {
    tag: Option<String>,
    digest: String,
}

#[derive(Serialize, Deserialize)]
struct Pending {
    digest: String,
    size: u64,
}

#[derive(Serialize, Deserialize)]
struct Journal {
    source: SourceLabel,
    original: Revision,
    pending: Option<Pending>,
    conflict: bool,
}

struct DocumentEndpoint {
    http: HttpSession,
    url: Url,
}

impl DocumentEndpoint {
    fn new(resource: NetworkResource, path: &Path) -> io::Result<Self> {
        let client = crate::HttpClient::builder()
            .redirect(reqwest::redirect::Policy::none())
            .timeout(Duration::from_secs(45))
            .build()
            .map_err(reqwest_error_to_io)?;
        let http = HttpSession {
            base_url: crate::normalize_http_base_url(&resource)?,
            resource,
            client,
        };
        let url = http.url_for_path(path, false)?;
        // The transfer client is also used for listings. Editing must stay on the
        // same origin and use the exact resource that supplied the validator.
        if url.origin() != http.base_url.origin() || !url.path().starts_with(http.base_url.path()) {
            return Err(io::Error::other("Adres pliku prowadzi poza serwer WebDAV"));
        }
        Ok(Self { http, url })
    }

    fn download(&self) -> io::Result<HttpResponse> {
        self.download_at(&self.url)
    }

    fn download_at(&self, url: &Url) -> io::Result<HttpResponse> {
        let response = self
            .http
            .request_builder(Method::GET, url.clone())
            .header(ACCEPT_ENCODING, "identity")
            .header(CACHE_CONTROL, "no-cache")
            .send()
            .map_err(reqwest_error_to_io)?;
        let response = ensure_http_success(response)?;
        if response.status() != StatusCode::OK || response.headers().contains_key("content-range") {
            return Err(io::Error::other(
                "Serwer WebDAV nie zwrócił całego dokumentu",
            ));
        }
        if response
            .headers()
            .get("content-encoding")
            .is_some_and(|value| value != "identity")
        {
            return Err(io::Error::other(
                "Serwer WebDAV zwrócił plik w nieobsługiwanym kodowaniu",
            ));
        }
        Ok(response)
    }

    fn current_revision(&self) -> io::Result<Revision> {
        let response = self.download()?;
        let tag = response_tag(&response);
        Ok(Revision {
            tag,
            digest: fingerprint(response, io::sink())?.digest,
        })
    }

    fn upload(&self, tag: &str, file: File, size: u64) -> io::Result<Upload> {
        if !is_strong_tag(tag) {
            return Err(io::Error::other("Brak silnego znacznika wersji pliku"));
        }
        let response = self
            .http
            .request_builder(Method::PUT, self.url.clone())
            .header(IF_MATCH, tag)
            .body(reqwest::blocking::Body::sized(file, size))
            .send()
            .map_err(reqwest_error_to_io)?;
        if matches!(
            response.status(),
            StatusCode::PRECONDITION_FAILED | StatusCode::NOT_FOUND
        ) {
            return Ok(Upload::Conflict);
        }
        let new_tag = response_tag(&response);
        confirm_webdav_change(response, "Serwer WebDAV nie potwierdził zapisu zmian")?;
        Ok(Upload::Accepted(new_tag))
    }
}

enum Upload {
    Accepted(Option<String>),
    Conflict,
}

fn is_strong_tag(tag: &str) -> bool {
    tag.strip_prefix('"')
        .and_then(|inner| inner.strip_suffix('"'))
        .is_some_and(|inner| {
            inner
                .bytes()
                .all(|byte| byte == b'!' || (b'#'..=b'~').contains(&byte))
        })
}

pub(super) fn response_tag(response: &HttpResponse) -> Option<String> {
    let mut tags = response.headers().get_all(ETAG).iter();
    let tag = tags.next()?.to_str().ok()?;
    (tags.next().is_none() && is_strong_tag(tag)).then(|| tag.to_owned())
}

fn fingerprint(mut reader: impl Read, mut writer: impl Write) -> io::Result<Pending> {
    let mut hash = Sha256::new();
    let mut buffer = vec![0; 128 * 1024];
    let mut size = 0;
    loop {
        let count = reader.read(&mut buffer)?;
        if count == 0 {
            return Ok(Pending {
                digest: format!("{:x}", hash.finalize()),
                size,
            });
        }
        let bytes = &buffer[..count];
        writer.write_all(bytes)?;
        hash.update(bytes);
        size += count as u64;
    }
}

pub(super) struct Edit {
    endpoint: DocumentEndpoint,
    root: PathBuf,
    pub(super) document: PathBuf,
    journal: Journal,
    clean_stamp: Option<LocalPathState>,
    /// Downloaded just now, so there is nothing to compare with the server.
    pub(super) fresh: bool,
    /// The server version waiting in the staging file for the user's choice.
    fetched: Option<Revision>,
    _lock: File,
}

pub(super) enum Freshness {
    /// The local copy is based on the version on the server.
    Current,
    /// The server version has replaced the local copy.
    Updated,
    /// Both sides have changed.
    Conflict,
    /// The server has another version, but a program holds the local copy.
    InUse,
    Server(io::Error),
}

fn question(freshness: &Freshness, name: &str) -> (Vec<String>, bool) {
    match freshness {
        Freshness::Server(error) if error.kind() == io::ErrorKind::NotFound => (
            vec![
                format!("Na serwerze nie ma już pliku {name}."),
                "Kopia lokalna jest nadal na tym komputerze.".to_owned(),
            ],
            false,
        ),
        Freshness::Server(error) => (
            vec![
                format!("Nie można sprawdzić pliku {name} na serwerze. {}", crate::error_text::for_display(error.to_string())),
                "Możesz otworzyć kopię lokalną z tego komputera. Plik na serwerze może być nowszy.".to_owned(),
            ],
            false,
        ),
        Freshness::InUse => (
            vec![
                format!("Na serwerze jest inna wersja pliku {name}, ale kopia lokalna jest teraz używana przez inny program."),
                "Aby pobrać wersję z serwera, zamknij dokument w tym programie i otwórz plik ponownie.".to_owned(),
            ],
            false,
        ),
        _ => (
            vec![
                format!("Plik {name} zmienił się na serwerze, a kopia lokalna ma zmiany, których tam nie ma."),
                format!("Kopia lokalna: jej zmiany nie zastąpią pliku na serwerze. Możesz ją wysłać pod inną nazwą. W menu Plik wybierz „{COPIES_LABEL}”, a potem „Zapisz obie kopie”."),
                format!("Wersja z serwera: kopia lokalna zostanie zachowana na liście „{COPIES_LABEL}”."),
            ],
            true,
        ),
    }
}

fn in_use(error: &io::Error) -> bool {
    matches!(error.raw_os_error(), Some(5 | 32 | 33))
}

pub(super) fn prepare(
    resource: NetworkResource,
    path: &Path,
    key: &str,
    progress: &mut ProgressReporter,
) -> io::Result<Edit> {
    Edit::prepare(
        resource,
        path,
        workspaces().join(key),
        |response, file, document| {
            progress.total = ItemCounts {
                files: 1,
                directories: 0,
                bytes: response.content_length().unwrap_or(0),
            };
            progress.update(
                "Pobieranie kopii roboczej z WebDAV.",
                Some(path),
                Some(document),
            );
            let result = fingerprint(response, progress.meter(file))?;
            progress.add_counts(
                ItemCounts {
                    files: 1,
                    directories: 0,
                    bytes: result.size,
                },
                "Kopia robocza pobrana.",
                Some(path),
                Some(document),
            );
            Ok(result)
        },
    )
}

impl Edit {
    fn prepare(
        resource: NetworkResource,
        path: &Path,
        root: PathBuf,
        download: impl FnOnce(HttpResponse, &File, &Path) -> io::Result<Pending>,
    ) -> io::Result<Self> {
        let endpoint = DocumentEndpoint::new(resource, path)?;
        let name = path
            .file_name()
            .and_then(|value| value.to_str())
            .filter(|name| file_apps::validate_filename(name).is_ok())
            .ok_or_else(|| io::Error::other("Nazwa pliku z WebDAV jest niedostępna w Windows"))?;
        let dir = root.join("Dokument");
        fs::create_dir_all(&dir)?;
        let document = dir.join(name);
        let lock = OpenOptions::new()
            .create(true)
            .truncate(false)
            .write(true)
            .share_mode(0)
            .open(root.join("session.lock"))
            .map_err(|error| {
                if error.raw_os_error() == Some(32) {
                    io::Error::other("Kopia robocza jest już używana w innym oknie Amiga FM")
                } else {
                    error
                }
            })?;
        let mut clean_stamp = None;
        let mut fresh = false;
        let journal = match fs::read(root.join(STATE)) {
            Ok(data) => serde_json::from_slice::<Journal>(&data).map_err(|_| {
                io::Error::other(format!(
                    "Nie można odczytać stanu edycji. Kopia robocza: {}",
                    document.display()
                ))
            })?,
            Err(error) if error.kind() == io::ErrorKind::NotFound && !document.exists() => {
                let response = endpoint.download()?;
                let tag = response_tag(&response);
                let staging = root.join(DOWNLOAD);
                let file = File::create(&staging)?;
                let downloaded = download(response, &file, &document).and_then(|pending| {
                    file.sync_all()?;
                    Ok(pending)
                });
                drop(file);
                let journal = match downloaded {
                    Ok(downloaded) => Journal {
                        source: SourceLabel {
                            file_name: name.to_owned(),
                            server: endpoint.url.host_str().unwrap_or_default().to_owned(),
                            folder: crate::remote_shell_path(
                                path.parent().unwrap_or(Path::new("/")),
                            ),
                        },
                        original: Revision {
                            tag,
                            digest: downloaded.digest,
                        },
                        pending: None,
                        conflict: false,
                    },
                    Err(error) => {
                        let _ = fs::remove_file(staging);
                        return Err(error);
                    }
                };
                // Persist the matching revision before exposing bytes to the editor.
                save_journal(&root, &journal)?;
                crate::transfer_io::rename_new(&staging, &document)?;
                clean_stamp = LocalPathState::regular_file(&document)?;
                fresh = true;
                journal
            }
            Err(_) => {
                return Err(io::Error::other(format!(
                    "Nie można wznowić edycji. Kopia robocza: {}",
                    document.display()
                )));
            }
        };
        if !document.is_file() {
            // A shutdown between the two first-publication writes leaves only the
            // staging file. Only recover it when its digest matches the journal.
            let stage = root.join(DOWNLOAD);
            let valid = journal.pending.is_none()
                && File::open(&stage)
                    .and_then(|file| fingerprint(file, io::sink()))
                    .is_ok_and(|bytes| bytes.digest == journal.original.digest);
            if !valid {
                return Err(io::Error::other(format!(
                    "Brak kopii roboczej w folderze {}",
                    dir.display()
                )));
            }
            crate::transfer_io::rename_new(&stage, &document)?;
            clean_stamp = LocalPathState::regular_file(&document)?;
        }
        Ok(Self {
            endpoint,
            root,
            document,
            journal,
            clean_stamp,
            fresh,
            fetched: None,
            _lock: lock,
        })
    }

    fn check(&mut self) -> io::Result<Freshness> {
        let response = match self.endpoint.download() {
            Ok(response) => response,
            Err(error) => return Ok(Freshness::Server(error)),
        };
        let tag = response_tag(&response);
        if !self.journal.conflict && tag.is_some() && tag == self.journal.original.tag {
            return Ok(Freshness::Current);
        }
        let stage = self.root.join(DOWNLOAD);
        let file = File::create(&stage)?;
        let digest = match fingerprint(response, &file) {
            Ok(downloaded) => downloaded.digest,
            Err(error) => {
                drop(file);
                let _ = fs::remove_file(stage);
                return Ok(Freshness::Server(error));
            }
        };
        file.sync_all()?;
        drop(file);
        let remote = Revision { tag, digest };
        let local = fingerprint(File::open(&self.document)?, io::sink())?;
        let saved = self.journal.pending.as_ref().is_some_and(|pending| pending.digest == remote.digest);
        // Our own save can have arrived without a confirmation.
        let current = saved
            || local.digest == remote.digest
            || !self.journal.conflict && remote.digest == self.journal.original.digest;
        if current {
            let _ = fs::remove_file(stage);
            if saved || local.digest == remote.digest {
                self.confirm(remote)?;
            } else {
                self.journal.original = remote;
                save_journal(&self.root, &self.journal)?;
            }
            return Ok(Freshness::Current);
        }
        if !self.journal.conflict
            && self.journal.pending.is_none()
            && local.digest == self.journal.original.digest
        {
            return self.take_server_version(remote);
        }
        self.conflict()?;
        self.fetched = Some(remote);
        Ok(Freshness::Conflict)
    }

    fn take_server_version(&mut self, remote: Revision) -> io::Result<Freshness> {
        // Editors cannot write while this is open, so no save can be lost in the swap.
        let mut held = OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ | FILE_SHARE_DELETE)
            .open(&self.document)?;
        let local = fingerprint(&mut held, io::sink())?;
        if self.journal.conflict
            || self.journal.pending.is_some()
            || local.digest != self.journal.original.digest
        {
            use std::io::Seek;
            held.rewind()?;
            self.set_aside(held, &local)?;
        } else {
            drop(held);
        }
        fs::rename(self.root.join(DOWNLOAD), &self.document)?;
        // After a crash here the next check finds the same content on both sides.
        self.confirm(remote)?;
        Ok(Freshness::Updated)
    }

    /// Saves the local document as a separate entry on the list of working copies.
    fn set_aside(&self, document: File, expected: &Pending) -> io::Result<()> {
        let key = self.root.file_name().unwrap_or_default().to_string_lossy();
        let mut number = 1;
        let root = loop {
            let root = self.root.with_file_name(format!("{key}-{number}"));
            match fs::create_dir(&root) {
                Ok(()) => break root,
                Err(error) if error.kind() == io::ErrorKind::AlreadyExists => number += 1,
                Err(error) => return Err(error),
            }
        };
        let result = (|| {
            let folder = root.join("Dokument");
            fs::create_dir(&folder)?;
            let output = File::create_new(folder.join(&self.journal.source.file_name))?;
            if fingerprint(document, &output)?.digest != expected.digest {
                return Err(io::Error::other("Nie można zachować kopii lokalnej"));
            }
            output.sync_all()?;
            save_journal(
                &root,
                &Journal {
                    source: self.journal.source.clone(),
                    original: Revision {
                        tag: self.journal.original.tag.clone(),
                        digest: self.journal.original.digest.clone(),
                    },
                    pending: None,
                    conflict: true,
                },
            )
        })();
        if result.is_err() {
            let _ = fs::remove_dir_all(root);
        }
        result
    }

    fn stage_save(&mut self, stable: &LocalPathState) -> io::Result<bool> {
        let stage = self.root.join(SAVE);
        let read = OpenOptions::new()
            .read(true)
            .share_mode(FILE_SHARE_READ | FILE_SHARE_DELETE)
            .open(&self.document)?;
        let output = File::create(&stage)?;
        let candidate = fingerprint(read, &output)?;
        if LocalPathState::regular_file(&self.document)?.as_ref() != Some(stable)
            || candidate.digest == self.journal.original.digest
        {
            drop(output);
            let _ = fs::remove_file(stage);
            return Ok(false);
        }
        output.sync_all()?;
        self.journal.pending = Some(candidate);
        if let Err(error) = save_journal(&self.root, &self.journal) {
            self.journal.pending = None;
            return Err(error);
        }
        Ok(true)
    }

    fn send_pending(&mut self, reconcile: bool) -> io::Result<SyncState> {
        let Some(pending) = &self.journal.pending else {
            return Ok(SyncState::Idle);
        };
        if reconcile {
            let remote = match self.endpoint.current_revision() {
                Ok(remote) => remote,
                Err(error) if error.kind() == io::ErrorKind::NotFound => return self.conflict(),
                Err(error) => return Err(error),
            };
            if remote.digest == pending.digest {
                return self.confirm(remote);
            }
            if remote.digest != self.journal.original.digest
                || remote.tag != self.journal.original.tag
            {
                return self.conflict();
            }
        }
        let tag = self
            .journal
            .original
            .tag
            .as_deref()
            .ok_or_else(|| io::Error::other("Brak silnego znacznika wersji pliku"))?;
        let mut input = File::open(self.root.join(SAVE))?;
        let saved = fingerprint(&mut input, io::sink())?;
        if saved.digest != pending.digest || saved.size != pending.size {
            return Err(io::Error::other(
                "Nie można odczytać zapisu czekającego na wysłanie",
            ));
        }
        use std::io::Seek;
        input.rewind()?;
        match self.endpoint.upload(tag, input, pending.size)? {
            Upload::Accepted(Some(tag)) => self.confirm(Revision {
                tag: Some(tag),
                digest: saved.digest,
            }),
            Upload::Accepted(None) => {
                let remote = match self.endpoint.current_revision() {
                    Ok(remote) => remote,
                    Err(error) if error.kind() == io::ErrorKind::NotFound => {
                        return self.conflict();
                    }
                    Err(error) => return Err(error),
                };
                if remote.digest == pending.digest {
                    self.confirm(remote)
                } else {
                    self.conflict()
                }
            }
            Upload::Conflict => self.conflict(),
        }
    }

    fn confirm(&mut self, revision: Revision) -> io::Result<SyncState> {
        let journal = Journal {
            source: self.journal.source.clone(),
            original: revision,
            pending: None,
            conflict: false,
        };
        save_journal(&self.root, &journal)?;
        self.journal = journal;
        let _ = fs::remove_file(self.root.join(SAVE));
        Ok(SyncState::Saved)
    }

    fn conflict(&mut self) -> io::Result<SyncState> {
        self.journal.conflict = true;
        save_journal(&self.root, &self.journal)?;
        Ok(SyncState::Conflict)
    }
}

fn save_journal(root: &Path, journal: &Journal) -> io::Result<()> {
    settings_io::write_settings(&root.join(STATE), &serde_json::to_vec(journal)?)
}

fn has_unsent_changes(document: &Path) -> bool {
    let journal = document
        .parent()
        .and_then(Path::parent)
        .and_then(|root| fs::read(root.join(STATE)).ok())
        .and_then(|data| serde_json::from_slice::<Journal>(&data).ok());
    let Some(journal) = journal else {
        return true;
    };
    if journal.conflict || journal.pending.is_some() {
        return true;
    }
    match File::open(document).and_then(|file| fingerprint(file, io::sink())) {
        Ok(local) => local.digest != journal.original.digest,
        Err(error) => error.kind() != io::ErrorKind::NotFound,
    }
}

#[derive(PartialEq, Eq)]
enum SyncState {
    Idle,
    Saved,
    Conflict,
}

struct Request {
    take_server: bool,
    answer: Sender<io::Result<Freshness>>,
}

fn watch(mut edit: Edit, requests: Receiver<Request>, sync_gate: &RwLock<()>, report: impl Fn(String)) {
    let location = edit.document.display().to_string();
    let name = crate::display_name(&edit.document);
    let preserve = |message: &str| report(format!("{message} Kopia robocza: {location}"));
    let mut stable = None;
    let mut processed = edit.clean_stamp.take();
    let mut retry_at = Instant::now();
    let mut reconcile = edit.journal.pending.is_some();
    let mut waiting = false;
    let mut queued = None;
    const NO_TAG: &str = "Serwer nie podał silnego znacznika wersji. Zapis zostanie w kopii roboczej.";
    if !edit.journal.conflict && edit.journal.original.tag.is_none() {
        preserve(NO_TAG);
    }
    loop {
        let request: Option<Request> = match queued.take() {
            Some(request) => Some(request),
            None => match requests.recv_timeout(POLL) {
                Ok(request) => Some(request),
                Err(RecvTimeoutError::Timeout) => None,
                Err(RecvTimeoutError::Disconnected) => break,
            },
        };
        if request.is_none()
            && (edit.journal.conflict || edit.journal.original.tag.is_none() || Instant::now() < retry_at)
        {
            continue;
        }
        let _sync = sync_gate.read().unwrap_or_else(std::sync::PoisonError::into_inner);
        // An update can stop this worker while it waits for the exclusive lock.
        match requests.try_recv() {
            Ok(request) => queued = Some(request),
            Err(TryRecvError::Empty) => {}
            Err(TryRecvError::Disconnected) => break,
        }
        if let Some(request) = request {
            let had_tag = edit.journal.original.tag.is_some();
            let result = match edit.fetched.take() {
                Some(remote) if request.take_server => edit.take_server_version(remote),
                _ => edit.check(),
            };
            if had_tag && edit.journal.original.tag.is_none() {
                preserve(NO_TAG);
            }
            if matches!(result, Ok(Freshness::Server(_))) {
                if edit.journal.conflict {
                    preserve("Plik na serwerze zmienił się lub został usunięty. Zmiany nie są wysyłane.");
                }
            } else {
                retry_at = Instant::now();
                waiting = false;
            }
            stable = None;
            processed = None;
            reconcile = edit.journal.pending.is_some();
            let _ = request.answer.send(match result {
                Err(error) if in_use(&error) => Ok(Freshness::InUse),
                result => result,
            });
            continue;
        }
        let result = (|| {
            if edit.journal.pending.is_none() {
                let Some(current) = LocalPathState::regular_file(&edit.document)? else {
                    return Ok(SyncState::Idle);
                };
                if stable.as_ref() != Some(&current) {
                    stable = Some(current);
                    return Ok(SyncState::Idle);
                }
                if processed.as_ref() == Some(&current) {
                    return Ok(SyncState::Idle);
                }
                let staged = edit.stage_save(&current)?;
                if LocalPathState::regular_file(&edit.document)?.as_ref() == Some(&current) {
                    processed = Some(current);
                }
                if !staged {
                    return Ok(SyncState::Idle);
                }
            }
            edit.send_pending(reconcile)
        })();
        match result {
            Ok(SyncState::Idle) => {}
            Ok(SyncState::Saved) => {
                report(format!("Zapisano na serwerze: {name}"));
                if edit.journal.original.tag.is_none() {
                    preserve(
                        "Serwer nie podał znacznika nowej wersji. Kolejne zmiany zapisz w kopii roboczej.",
                    );
                }
                reconcile = false;
                waiting = false;
            }
            Ok(SyncState::Conflict) => {
                preserve("Plik na serwerze zmienił się lub został usunięty.");
            }
            Err(error)
                if edit.journal.pending.is_none()
                    && matches!(error.raw_os_error(), Some(2 | 32 | 33)) =>
            {
                // Editors can keep the file open for writing or momentarily
                // remove its name while replacing it with a new file.
                stable = None;
            }
            Err(error) => {
                reconcile = edit.journal.pending.is_some();
                retry_at = Instant::now() + RETRY;
                if !waiting {
                    preserve(&format!("Zapis czeka na ponowienie. {error}"));
                    waiting = true;
                }
            }
        }
    }
}

struct Session {
    document: PathBuf,
    requests: Sender<Request>,
    watcher: std::thread::JoinHandle<()>,
}

#[derive(Default)]
pub(super) struct Sessions {
    active: HashMap<String, Session>,
    sync_gate: Arc<RwLock<()>>,
    messages: Option<Receiver<String>>,
    sender: Option<Sender<String>>,
}

impl Sessions {
    pub(super) fn local_copy(&self, key: &str) -> Option<&Path> {
        self.active
            .get(key)
            .filter(|session| !session.watcher.is_finished())
            .map(|session| session.document.as_path())
    }

    /// Asks the watcher, which owns the copy, to compare it with the server or to replace it.
    fn ask(&self, key: &str, take_server: bool) -> Option<Receiver<io::Result<Freshness>>> {
        let (answer, receiver) = mpsc::channel();
        let request = Request { take_server, answer };
        self.active.get(key)?.requests.send(request).ok()?;
        Some(receiver)
    }

    pub(super) fn has_open_copies(&self) -> bool {
        !self.active.is_empty()
    }

    /// Names of the open copies with changes that the server has not confirmed.
    pub(super) fn unsent(&self) -> Vec<String> {
        let mut names = self
            .active
            .values()
            .filter(|session| has_unsent_changes(&session.document))
            .map(|session| crate::display_name(&session.document))
            .collect::<Vec<_>>();
        names.sort();
        names
    }

    pub(super) fn sync_gate(&self) -> Arc<RwLock<()>> {
        Arc::clone(&self.sync_gate)
    }

    pub(super) fn stop(&mut self) {
        self.active.clear();
    }

    pub(super) fn start(
        &mut self,
        key: String,
        edit: Edit,
        hwnd: usize,
        event: u32,
    ) -> io::Result<()> {
        let sender = self
            .sender
            .get_or_insert_with(|| {
                let (sender, receiver) = mpsc::channel();
                self.messages = Some(receiver);
                sender
            })
            .clone();
        let (requests, receiver) = mpsc::channel();
        let path = edit.document.clone();
        let sync_gate = self.sync_gate();
        let watcher = std::thread::Builder::new()
            .name("webdav-edit".to_owned())
            .spawn(move || {
                watch(edit, receiver, &sync_gate, |message| {
                    if sender.send(message).is_ok() {
                        unsafe {
                            windows_sys::Win32::UI::WindowsAndMessaging::PostMessageW(
                                hwnd as _, event, 0, 0,
                            );
                        }
                    }
                });
            })?;
        self.active.insert(key, Session { document: path, requests, watcher });
        Ok(())
    }

    pub(super) fn messages(&self) -> Vec<String> {
        self.messages
            .as_ref()
            .map(|receiver| receiver.try_iter().collect())
            .unwrap_or_default()
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::{BufRead, BufReader};
    use std::net::TcpListener;
    use std::thread::{self, JoinHandle};

    struct Expected {
        method: &'static str,
        tag: Option<&'static str>,
        body: &'static [u8],
        status: Option<&'static str>,
        response_tag: Option<&'static str>,
        response: &'static [u8],
    }

    fn get(tag: Option<&'static str>, response: &'static [u8]) -> Expected {
        Expected {
            method: "GET",
            tag: None,
            body: b"",
            status: Some("200 OK"),
            response_tag: tag,
            response,
        }
    }

    fn put(
        tag: &'static str,
        body: &'static [u8],
        status: Option<&'static str>,
        response_tag: Option<&'static str>,
    ) -> Expected {
        Expected {
            method: "PUT",
            tag: Some(tag),
            body,
            status,
            response_tag,
            response: b"",
        }
    }

    fn server(script: Vec<Expected>) -> (NetworkResource, JoinHandle<()>) {
        let listener = TcpListener::bind("127.0.0.1:0").unwrap();
        let address = listener.local_addr().unwrap();
        listener.set_nonblocking(true).unwrap();
        let fixture = thread::spawn(move || {
            for expected in script {
                let start = Instant::now();
                let (mut socket, _) = loop {
                    match listener.accept() {
                        Ok(connection) => break connection,
                        Err(error)
                            if error.kind() == io::ErrorKind::WouldBlock
                                && start.elapsed() < Duration::from_secs(8) =>
                        {
                            thread::sleep(Duration::from_millis(15))
                        }
                        Err(error) => panic!("{} did not arrive: {error}", expected.method),
                    }
                };
                socket.set_nonblocking(false).unwrap();
                socket
                    .set_read_timeout(Some(Duration::from_secs(4)))
                    .unwrap();
                let mut reader = BufReader::new(socket.try_clone().unwrap());
                let mut line = String::new();
                reader.read_line(&mut line).unwrap();
                assert_eq!(
                    line,
                    format!(
                        "{} /dom/%C5%BB%C3%B3%C5%82%C4%87%2050%25.txt HTTP/1.1\r\n",
                        expected.method
                    )
                );
                let mut tag = None;
                let mut size = 0;
                loop {
                    line.clear();
                    assert!(reader.read_line(&mut line).unwrap() > 0);
                    if line == "\r\n" {
                        break;
                    }
                    let (name, value) = line.split_once(':').unwrap();
                    if name.eq_ignore_ascii_case("if-match") {
                        tag = Some(value.trim().to_owned());
                    }
                    if name.eq_ignore_ascii_case("content-length") {
                        size = value.trim().parse().unwrap();
                    }
                }
                assert_eq!(tag.as_deref(), expected.tag);
                let mut body = vec![0; size];
                reader.read_exact(&mut body).unwrap();
                assert_eq!(body, expected.body);
                if let Some(status) = expected.status {
                    write!(
                        socket,
                        "HTTP/1.1 {status}\r\nContent-Length: {}\r\nConnection: close\r\n",
                        expected.response.len()
                    )
                    .unwrap();
                    if let Some(tag) = expected.response_tag {
                        write!(socket, "ETag: {tag}\r\n").unwrap();
                    }
                    write!(socket, "\r\n").unwrap();
                    socket.write_all(expected.response).unwrap();
                }
            }
        });
        (
            NetworkResource {
                host: format!("http://{address}/dom/"),
                protocol: NetworkProtocol::WebDav,
                anonymous: true,
                ..NetworkResource::default()
            },
            fixture,
        )
    }

    fn edit(resource: &NetworkResource, root: &Path) -> Edit {
        let origin = Path::new("/Żółć 50%.txt");
        assert!(supports(resource, origin));
        Edit::prepare(
            resource.clone(),
            origin,
            root.to_owned(),
            |body, file, _| fingerprint(body, file),
        )
        .unwrap()
    }

    fn fixture_dir(name: &str) -> PathBuf {
        std::env::temp_dir()
            .join("AmigaFmWebDavEditTests")
            .join(format!("{}-{name}", std::process::id()))
    }

    fn stage(edit: &mut Edit, content: &[u8]) {
        fs::write(&edit.document, content).unwrap();
        let stamp = LocalPathState::regular_file(&edit.document)
            .unwrap()
            .unwrap();
        assert!(edit.stage_save(&stamp).unwrap());
    }

    #[test]
    fn strong_tags_only_and_eligible_documents_only() {
        for value in [
            "*",
            "W/\"1\"",
            "\"etag\", \"second\"",
            "\"inner\"quote\"",
            "plain",
        ] {
            assert!(!is_strong_tag(value), "{value}");
        }
        assert!(is_strong_tag("\"s-05\""));
        let profile = NetworkResource {
            protocol: NetworkProtocol::WebDav,
            host: "https://example.test/dav/".to_owned(),
            ..NetworkResource::default()
        };
        assert!(supports(&profile, Path::new("/Dokument.DOCX")));
        assert!(!supports(&profile, Path::new("/Audio.MP3")));
        let clear = NetworkResource {
            host: "http://example.test/dav/".to_owned(),
            ..profile
        };
        assert!(!supports(&clear, Path::new("/Dokument.DOCX")));
    }

    #[test]
    fn conflicted_workspace_recovers_only_through_the_original_profile() {
        let base = fixture_dir("source-profile");
        let original = Path::new("/projekt/Żółć %20.txt");
        let resource = NetworkResource {
            protocol: NetworkProtocol::WebDav,
            host: "https://example.test/zespol".to_owned(),
            username: "użytkownik".to_owned(),
            ..NetworkResource::default()
        };
        let other_user = NetworkResource {
            username: "inny".to_owned(),
            ..resource.clone()
        };
        let other_share = NetworkResource {
            host: "https://example.test/archiwum".to_owned(),
            ..resource.clone()
        };
        let root = base.join(key(&resource, original).unwrap());
        let document = root.join("Dokument").join("Żółć %20.txt");
        fs::create_dir_all(document.parent().unwrap()).unwrap();
        fs::write(&document, b"saved file").unwrap();
        save_journal(
            &root,
            &Journal {
                source: SourceLabel {
                    file_name: "Żółć %20.txt".to_owned(),
                    server: "example.test".to_owned(),
                    folder: "/projekt".to_owned(),
                },
                original: Revision {
                    tag: Some("\"older\"".to_owned()),
                    digest: String::new(),
                },
                pending: None,
                conflict: true,
            },
        )
        .unwrap();
        let absent = copies(&base, &[&other_share, &other_user]).unwrap();
        assert!(absent[0].origin.is_none());
        assert_eq!(absent[0].document, document);
        let recovered = copies(&base, &[&other_share, &resource, &other_user]).unwrap();
        assert!(recovered[0].origin.as_ref().is_some_and(|(profile, path)| {
            profile.username == resource.username && path == original
        }));
        fs::remove_dir_all(&base).unwrap();
    }

    #[test]
    fn watcher_uploads_in_place_and_replaced_files_using_each_confirmed_revision() {
        let (resource, server) = server(vec![
            get(Some("\"1\""), b"original"),
            put("\"1\"", b"first", Some("204 No Content"), Some("\"2\"")),
            put("\"2\"", b"second", Some("204 No Content"), None),
            get(Some("\"3\""), b"second"),
        ]);
        let root = fixture_dir("watcher");
        let edit = edit(&resource, &root);
        assert_eq!(fs::read(&edit.document).unwrap(), b"original");
        let document = edit.document.clone();
        let (stop, receiver) = mpsc::channel();
        let (messages, output) = mpsc::channel();
        let watcher = thread::spawn(move || {
            watch(edit, receiver, &RwLock::new(()), |message| {
                messages.send(message).unwrap();
            })
        });
        fs::write(&document, b"first").unwrap();
        assert_eq!(
            output.recv_timeout(Duration::from_secs(6)).unwrap(),
            "Zapisano na serwerze: Żółć 50%.txt"
        );
        let replacement = root.join("editor.tmp");
        fs::write(&replacement, b"second").unwrap();
        fs::rename(&replacement, &document).unwrap();
        assert_eq!(
            output.recv_timeout(Duration::from_secs(6)).unwrap(),
            "Zapisano na serwerze: Żółć 50%.txt"
        );
        drop(stop);
        watcher.join().unwrap();
        server.join().unwrap();
        let journal: Journal =
            serde_json::from_slice(&fs::read(root.join(STATE)).unwrap()).unwrap();
        assert!(journal.pending.is_none());
        assert_eq!(journal.original.tag.as_deref(), Some("\"3\""));
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn failed_precondition_preserves_local_work_and_blocks_upload_after_reopening() {
        let (resource, server) = server(vec![
            get(Some("\"1\""), b"original"),
            put("\"1\"", b"mine", Some("412 Precondition Failed"), None),
        ]);
        let root = fixture_dir("conflict");
        {
            let mut work = edit(&resource, &root);
            stage(&mut work, b"mine");
            assert!(work.send_pending(false).unwrap() == SyncState::Conflict);
            assert_eq!(fs::read(&work.document).unwrap(), b"mine");
        }
        server.join().unwrap();
        let recovered = edit(&resource, &root);
        assert!(recovered.journal.conflict);
        assert_eq!(fs::read(&recovered.document).unwrap(), b"mine");
        assert_eq!(fs::read(root.join(SAVE)).unwrap(), b"mine");
        drop(recovered);
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn connection_lost_after_commit_reconciles_pending_edit_after_restart() {
        let (resource, server) = server(vec![
            get(Some("\"1\""), b"original"),
            put("\"1\"", b"saved", None, None),
            get(Some("\"2\""), b"saved"),
            put("\"2\"", b"newer", Some("204 No Content"), Some("\"3\"")),
        ]);
        let root = fixture_dir("resume");
        {
            let mut work = edit(&resource, &root);
            stage(&mut work, b"saved");
            assert!(work.send_pending(false).is_err());
            fs::write(&work.document, b"newer").unwrap();
        }
        let mut recovered = edit(&resource, &root);
        assert!(recovered.send_pending(true).unwrap() == SyncState::Saved);
        stage(&mut recovered, b"newer");
        assert!(recovered.send_pending(false).unwrap() == SyncState::Saved);
        assert_eq!(fs::read(&recovered.document).unwrap(), b"newer");
        assert!(!root.join(SAVE).exists());
        drop(recovered);
        server.join().unwrap();
        fs::remove_dir_all(&root).unwrap();
    }

    fn reopen(resource: &NetworkResource, root: &Path) -> (Edit, Freshness) {
        let mut edit = edit(resource, root);
        assert!(!edit.fresh);
        let freshness = edit.check().unwrap();
        (edit, freshness)
    }

    #[test]
    fn reopening_a_clean_copy_downloads_only_a_changed_server_version() {
        let (resource, server) = server(vec![
            get(Some("\"1\""), b"original"),
            get(Some("\"1\""), b"original"),
            get(Some("\"2\""), b"newer"),
            get(Some("\"3\""), b"newest"),
        ]);
        let root = fixture_dir("refresh");
        assert!(edit(&resource, &root).fresh);
        assert!(matches!(reopen(&resource, &root).1, Freshness::Current));
        let (mut work, freshness) = reopen(&resource, &root);
        assert!(matches!(freshness, Freshness::Updated));
        assert_eq!(fs::read(&work.document).unwrap(), b"newer");
        // An editor that holds the document keeps it, and nothing is lost.
        let editor = OpenOptions::new().write(true).share_mode(FILE_SHARE_READ).open(&work.document).unwrap();
        assert!(work.check().is_err_and(|error| in_use(&error)));
        drop(editor);
        assert_eq!(fs::read(&work.document).unwrap(), b"newer");
        server.join().unwrap();
        // The server is gone now.
        let Freshness::Server(error) = work.check().unwrap() else { panic!("expected a connection error") };
        let (lines, _) = question(&Freshness::Server(error), "Żółć 50%.txt");
        assert!(lines[0].starts_with("Nie można sprawdzić pliku Żółć 50%.txt na serwerze. "), "{}", lines[0]);
        assert_eq!(fs::read(&work.document).unwrap(), b"newer");
        drop(work);
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn a_conflict_keeps_both_versions_and_can_continue_from_the_server_one() {
        let (resource, server) = server(vec![
            get(Some("\"1\""), b"original"),
            get(Some("\"2\""), b"theirs"),
            get(Some("\"2\""), b"theirs"),
            put("\"2\"", b"merged", Some("204 No Content"), Some("\"3\"")),
        ]);
        let base = fixture_dir("both-changed");
        let root = base.join(key(&resource, Path::new("/Żółć 50%.txt")).unwrap());
        let document = edit(&resource, &root).document.clone();
        fs::write(&document, b"mine").unwrap();
        let (work, freshness) = reopen(&resource, &root);
        assert!(matches!(freshness, Freshness::Conflict));
        assert!(question(&freshness, "plik").1);
        assert_eq!(fs::read(&document).unwrap(), b"mine");
        drop(work);

        let (mut work, _) = reopen(&resource, &root);
        let remote = work.fetched.take().unwrap();
        assert!(matches!(work.take_server_version(remote).unwrap(), Freshness::Updated));
        assert_eq!(fs::read(&document).unwrap(), b"theirs");
        let listed = copies(&base, &[&resource]).unwrap();
        assert_eq!(listed.len(), 2);
        let kept = listed.iter().find(|copy| copy.document != document).unwrap();
        assert_eq!(fs::read(&kept.document).unwrap(), b"mine");
        assert!(kept.label.contains("Konflikt wersji") && kept.origin.is_some());

        stage(&mut work, b"merged");
        assert!(work.send_pending(false).unwrap() == SyncState::Saved);
        drop(work);
        server.join().unwrap();
        fs::remove_dir_all(&base).unwrap();
    }

    #[test]
    fn unsent_changes_stay_when_only_they_are_new_or_the_server_already_has_them() {
        let (resource, server) = server(vec![
            get(Some("\"1\""), b"original"),
            get(Some("\"1b\""), b"original"),
            get(Some("\"2\""), b"mine"),
        ]);
        let root = fixture_dir("unsent");
        let document = edit(&resource, &root).document.clone();
        fs::write(&document, b"mine").unwrap();
        let (mut work, freshness) = reopen(&resource, &root);
        assert!(matches!(freshness, Freshness::Current));
        assert_eq!(work.journal.original.tag.as_deref(), Some("\"1b\""));
        // The upload arrived, but its confirmation did not.
        stage(&mut work, b"mine");
        assert!(matches!(work.check().unwrap(), Freshness::Current));
        assert!(work.journal.pending.is_none() && !work.journal.conflict);
        assert_eq!(fs::read(&document).unwrap(), b"mine");
        drop(work);
        server.join().unwrap();
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn an_open_session_answers_questions_about_its_copy() {
        let (resource, server) = server(vec![
            get(Some("\"1\""), b"original"),
            get(Some("\"2\""), b"newer"),
        ]);
        let root = fixture_dir("session");
        let mut sessions = Sessions::default();
        sessions.start("k".to_owned(), edit(&resource, &root), 0, 0).unwrap();
        let document = sessions.local_copy("k").unwrap().to_owned();
        let answer = sessions.ask("k", false).unwrap().recv_timeout(Duration::from_secs(6)).unwrap();
        assert!(matches!(answer, Ok(Freshness::Updated)));
        assert_eq!(fs::read(&document).unwrap(), b"newer");
        assert!(sessions.ask("other", false).is_none());
        assert!(sessions.unsent().is_empty());
        fs::write(&document, b"not sent").unwrap();
        assert_eq!(sessions.unsent(), ["Żółć 50%.txt"]);
        let watcher = sessions.active.remove("k").unwrap().watcher;
        watcher.join().unwrap();
        server.join().unwrap();
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn weak_tag_opens_a_working_copy_without_upload() {
        let (resource, server) = server(vec![get(Some("W/\"1\""), b"original")]);
        let root = fixture_dir("weak");
        let edit = edit(&resource, &root);
        assert!(edit.journal.original.tag.is_none());
        let document = edit.document.clone();
        let (stop, receiver) = mpsc::channel();
        let (messages, output) = mpsc::channel();
        let watcher = thread::spawn(move || {
            watch(edit, receiver, &RwLock::new(()), |message| {
                messages.send(message).unwrap();
            })
        });
        assert!(
            output
                .recv_timeout(Duration::from_secs(3))
                .unwrap()
                .contains("Zapis zostanie w kopii roboczej")
        );
        fs::write(&document, b"local only").unwrap();
        assert!(output.recv_timeout(POLL * 2).is_err());
        drop(stop);
        watcher.join().unwrap();
        server.join().unwrap();
        assert_eq!(fs::read(&document).unwrap(), b"local only");
        assert!(!root.join(SAVE).exists());
        fs::remove_dir_all(&root).unwrap();
    }
}

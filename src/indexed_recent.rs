#[path="indexed_cloud.rs"]
mod cloud;
use super::command_picker::{self, Entry, Mode, Target};
use super::file_results::{ResultCommand, ResultMutation, ResultPosition, ResultView};
use super::panel_navigation::windows_folder;

use super::recent_files::HistoryAction;
use super::*;
use std::{path::{Component, Prefix}, sync::atomic::AtomicUsize};
use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_DIRECTORY, FILE_ATTRIBUTE_HIDDEN, FILE_ATTRIBUTE_SYSTEM};

pub(super) const TITLE: &str = "Ostatnie pliki z indeksu Windows i chmur";
pub(super) const RESULTS_READY: u32 = WM_APP + 14;
pub(super) const LOADING: &str = "Wczytywanie ostatnich plików…";
const LIMIT: usize = 200;
const TIMEOUT: Duration = Duration::from_secs(14);
const MAX_INDEX_OUTPUT: u64 = 4 * 1024 * 1024;
const MAX_INDEX_WHERE_UNITS: usize = 32_767;
const EXCLUSIONS_COMMAND: &str = "Wykluczone foldery…";
static NEXT_REQUEST: AtomicUsize = AtomicUsize::new(1);
const QUERY: &str = r#"
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$connection = [System.Data.OleDb.OleDbConnection]::new('Provider=Search.CollatorDSO.1;Extended Properties=Application=Windows;')
function Convert-ToUnixSeconds($value) {
    if ($value -is [DateTime]) {
        return ([DateTimeOffset]::new([DateTime]::SpecifyKind($value, [DateTimeKind]::Utc))).ToUnixTimeSeconds()
    }
    return 0
}
try {
    $connection.Open()
    $command = $connection.CreateCommand()
    $command.CommandTimeout = 2
    $scope = $env:AMIGAFM_INDEX_WHERE
    $omitWork = $env:AMIGAFM_OMIT_WORK -eq '1'
    $technical = '(?i)^(.+?/(?:Codex/\d{4}-\d\d-\d\d/[^/]+/work|__pycache__|\.venv|\.pytest_cache|\.mypy_cache|\.ruff_cache|\.git/objects|target/(?:debug|release)/\.fingerprint))/'
    # Exclude dense runs of build files before taking the most recent rows.
    # Only use indexed paths. Do not walk disks or cloud folders.
    $ignored = @{}
    if ($omitWork) {
        foreach ($sort in 'System.DateCreated', 'System.DateModified') {
            for ($pass = 0; $pass -lt 5; $pass++) {
                $command.CommandText = "SELECT TOP 4096 System.ItemUrl FROM SYSTEMINDEX WHERE $scope ORDER BY $sort DESC"
                $reader = $command.ExecuteReader()
                $previous = $ignored.Count
                $ordinary = 0
                try {
                    while ($reader.Read() -and $ordinary -lt 200 -and $ignored.Count -lt 128) {
                        $url = ([string]$reader[0]).Replace('\', '/')
                        if ($url -notmatch $technical) { $ordinary++; continue }
                        $folder = $Matches[1]
                        if ($ignored.ContainsKey($folder) -or $folder -notmatch '^file:[A-Za-z]:/') { continue }
                        $extra = " AND NOT SCOPE='" + $folder.Replace("'", "''") + "'"
                        if ($scope.Length + $extra.Length -gt 32767) { break }
                        $scope += $extra
                        $ignored[$folder] = $true
                    }
                } finally { $reader.Dispose() }
                if ($ordinary -ge 200 -or $ignored.Count -eq $previous) { break }
            }
        }
    }
    foreach ($date in 'System.DateCreated', 'System.DateModified') {
        # Filter before the per-date limit. Avoid expensive LIKE scans across the index.
        $batch = if ($omitWork) { 4096 } else { 200 }
        $accepted = 0
        $command.CommandText = "SELECT TOP $batch System.ItemUrl, System.DateCreated, System.DateModified, System.FileAttributes FROM SYSTEMINDEX WHERE $scope ORDER BY $date DESC"
        $reader = $command.ExecuteReader()
        try {
            while ($accepted -lt 200 -and $reader.Read()) {
                if ($reader[0] -isnot [string]) { continue }
                if ($omitWork) {
                    $url = ([string]$reader[0]).Replace('\', '/')
                    if ($url -match $technical) { continue }
                }
                $accepted++
                $attributes = if ($reader[3] -is [DBNull]) { 0 } else { [uint32]$reader[3] }
                [Console]::WriteLine((
                    [ordered]@{
                        url = $reader[0]
                        created = Convert-ToUnixSeconds $reader[1]
                        modified = Convert-ToUnixSeconds $reader[2]
                        attributes = $attributes
                    } | ConvertTo-Json -Compress))
            }
        } finally {
            $reader.Dispose()
        }
    }
} finally {
    $connection.Dispose()
}
"#;

#[derive(Deserialize)]
struct IndexedFile {
    #[serde(rename = "url", deserialize_with = "deserialize_index_path")]
    path: PathBuf,
    created: u64,
    modified: u64,
    attributes: u32,
}

fn deserialize_index_path<'de, D: serde::Deserializer<'de>>(deserializer: D) -> Result<PathBuf, D::Error> {
    let url = String::deserialize(deserializer)?;
    index_url_path(&url).ok_or_else(|| serde::de::Error::custom("Nieprawidłowy adres plikowy w indeksie Windows"))
}

fn index_url_path(url: &str) -> Option<PathBuf> {
    let (scheme, address) = url.split_once(':')?;
    if !scheme.eq_ignore_ascii_case("file") {
        return None;
    }
    let raw = if let Some(local) = address.strip_prefix("///") {
        local
    } else if address.starts_with('/') && !address.starts_with("//") {
        &address[1..]
    } else {
        address
    };
    // Windows Search returns filesystem names literally, including '#' and '%'.
    let path = PathBuf::from(raw.replace('/', "\\"));
    is_windows_path(&path).then_some(path)
}

fn is_windows_path(path: &Path) -> bool {
    path.is_absolute() && matches!(path.components().next(), Some(Component::Prefix(prefix))
        if matches!(prefix.kind(), Prefix::Disk(_) | Prefix::VerbatimDisk(_) | Prefix::UNC(_, _) | Prefix::VerbatimUNC(_, _)))
}

impl IndexedFile {
    fn timestamp(&self) -> u64 {
        self.created.max(self.modified)
    }

    fn entry(&self, index: usize, announce_folder: bool) -> Entry {
        let label = if self.created >= self.modified { "Utworzono" } else { "Zmieniono" };
        let date = UNIX_EPOCH.checked_add(Duration::from_secs(self.timestamp()))
            .and_then(format_system_time_label).unwrap_or_default();
        let name = display_name(&self.path);
        let folder = self.path.parent().unwrap_or(&self.path).display();
        Entry {
            target: Target::IndexedFile { index, action: HistoryAction::Open },
            label: if announce_folder { format!("{name}. Folder {folder}. {label} {date}.") } else { format!("{name}. {label} {date}.") },
            search_name: Some(name),
        }
    }
}

#[derive(Clone, Default, PartialEq, Eq)]
struct Scope {
    show_hidden: bool,
    omit_work_files: bool,
    cloud_roots: Vec<PathBuf>,
    excluded_folders: Vec<PathBuf>,
}

#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(transparent)]
pub(super) struct ExcludedFolders(Vec<PathBuf>);

impl ExcludedFolders {
    pub(super) fn is_empty(&self) -> bool {
        self.0.is_empty()
    }

    pub(super) fn text(&self) -> String {
        self.0.iter().map(|path| path.to_string_lossy()).collect::<Vec<_>>().join("\r\n")
    }

    pub(super) fn from_text(text: &str, options: ViewOptions) -> Result<Self, String> {
        let mut paths = Vec::new();
        let mut seen = HashSet::new();
        for (row, line) in text.lines().enumerate() {
            let line = line.trim();
            if line.is_empty() {
                continue;
            }
            let path = line.strip_prefix('"').and_then(|path| path.strip_suffix('"')).unwrap_or(line);
            let path = exclusion_path(Path::new(path)).ok_or_else(|| format!(
                "Wiersz {}. Wpisz pełną ścieżkę folderu, np. C:\\Pobrane\\Archiwum.", row + 1,
            ))?;
            if seen.insert(folder_key(&path)) {
                paths.push(path);
            }
        }
        let folders = Self(paths);
        if !folders.is_empty() {
            Scope::for_options(options, &folders).checked_where_clause()?;
        }
        Ok(folders)
    }

    pub(super) fn validated(mut self) -> Self {
        let mut seen = HashSet::new();
        self.0 = self.0.iter().filter_map(|path| exclusion_path(path))
            .filter(|path| seen.insert(folder_key(path))).collect();
        self
    }
}

fn exclusion_path(path: &Path) -> Option<PathBuf> {
    if path.to_str().is_none_or(|value| value.contains(['\n', '\r', '\0'])) || !is_windows_path(path) {
        return None;
    }
    let path = PathBuf::from(index_path(path).replace('/', "\\"));
    let valid_name = |name: &OsStr| name.to_str().is_some_and(|name| !name.is_empty()
        && !name.chars().any(|ch| ch.is_control() || matches!(ch, '<' | '>' | ':' | '"' | '|' | '?' | '*')));
    let valid = path.components().all(|component| match component {
        Component::Prefix(prefix) => match prefix.kind() {
            Prefix::Disk(_) => true,
            Prefix::UNC(server, share) => valid_name(server) && valid_name(share),
            _ => false,
        },
        Component::Normal(name) => valid_name(name),
        Component::RootDir | Component::CurDir => true,
        Component::ParentDir => false,
    });
    valid.then(|| path.components().collect())
}

fn folder_key(path: &Path) -> String {
    index_path(path).trim_end_matches('/').to_lowercase()
}

impl Scope {
    fn for_options(options: ViewOptions, custom: &ExcludedFolders) -> Self {
        use windows::Win32::UI::Shell::{
            FOLDERID_LocalAppData, FOLDERID_LocalAppDataLow, FOLDERID_Profile, FOLDERID_ProgramData,
            FOLDERID_ProgramFiles, FOLDERID_ProgramFilesX86, FOLDERID_RoamingAppData, FOLDERID_Windows,
        };

        let mut excluded_folders = custom.0.clone();
        if options.omit_application_folders_from_recent {
            excluded_folders.extend([
                FOLDERID_LocalAppData, FOLDERID_LocalAppDataLow, FOLDERID_RoamingAppData,
                FOLDERID_ProgramData, FOLDERID_ProgramFiles, FOLDERID_ProgramFilesX86,
                FOLDERID_Windows,
            ].iter().filter_map(|id| windows_folder(id).ok()).filter(|path| path.parent().is_some()));
            if let Ok(profile) = windows_folder(&FOLDERID_Profile) {
                excluded_folders.push(profile.join("AppData"));
            }
        }
        let mut seen = HashSet::new();
        excluded_folders = excluded_folders.iter().filter_map(|path| exclusion_path(path))
            .filter(|path| seen.insert(folder_key(path))).collect();
        Self { show_hidden: options.show_hidden, omit_work_files: options.omit_application_folders_from_recent, cloud_roots: Vec::new(), excluded_folders }
    }

    fn where_clause(&self) -> String {
        let mut clause = "SCOPE='file:' AND System.Kind <> 'folder'".to_owned();
        for folder in &self.excluded_folders {
            let path = index_path(folder).replace('\'', "''");
            clause.push_str(&format!(" AND NOT SCOPE='file:{path}'"));
        }
        clause
    }

    fn checked_where_clause(&self) -> Result<String, &'static str> {
        let clause = self.where_clause();
        if clause.encode_utf16().count() > MAX_INDEX_WHERE_UNITS {
            return Err("Lista wykluczeń przekracza rozmiar zapytania obsługiwany przez Windows. Skróć listę folderów.");
        }
        Ok(clause)
    }
}

fn index_path(path: &Path) -> String {
    let url = path.to_string_lossy().replace('\\', "/");
    if let Some(verbatim) = url.strip_prefix("//?/") {
        if verbatim.get(..4).is_some_and(|prefix| prefix.eq_ignore_ascii_case("UNC/")) {
            format!("//{}", &verbatim[4..])
        } else {
            verbatim.to_owned()
        }
    } else {
        url
    }
}

#[derive(Default)]
pub(super) struct Snapshot {
    scope: Scope,
    files: Option<Vec<IndexedFile>>,
    pub(super) view: ResultView,
    mutations: HashMap<PathBuf, IndexMutation>,
}

struct IndexMutation {
    created: u64,
    modified: u64,
    replacement: Option<PathBuf>,
}

impl Snapshot {
    pub(super) fn change_marks(&mut self, command: ResultCommand, position: &ResultPosition) -> String {
        let files = self.files.as_deref().unwrap_or_default();
        position.files(Mode::IndexedRecent, |index| files.get(index).map(|file| file.path.as_path())).change_marks(command, &mut self.view.marked)
    }

    pub(super) fn extend_selection(
        &mut self,
        range: &mut Option<range_selection::RangeSelection>,
        row: usize,
        next: usize,
        index_at: impl Fn(usize) -> Option<usize>,
    ) -> Vec<usize> {
        let files = self.files.as_deref().unwrap_or_default();
        range_selection::extend_to(range, &mut self.view.marked, row, next, |row| {
            index_at(row).and_then(|index| files.get(index)).map(|file| file.path.as_path())
        })
    }

    fn record_mutation(&mut self, from: &Path, replacement: Option<&Path>, created: u64, modified: u64) {
        self.mutations.retain(|original, mutation| {
            if mutation.replacement.as_deref() == Some(from) {
                mutation.replacement = replacement.map(Path::to_path_buf);
            }
            mutation.replacement.as_ref() != Some(original)
        });
        self.mutations.insert(from.to_path_buf(), IndexMutation {
            created, modified, replacement: replacement.map(Path::to_path_buf),
        });
        if self.view.marked.remove(from) && let Some(path) = replacement {
            self.view.marked.insert(path.to_path_buf());
        }
    }

    fn renamed(&mut self, index: usize, destination: PathBuf) {
        let Some(file) = self.files.as_mut().and_then(|files| files.get_mut(index)) else { return; };
        let previous = std::mem::replace(&mut file.path, destination.clone());
        let (created, modified) = (file.created, file.modified);
        self.record_mutation(&previous, Some(&destination), created, modified);
    }

    fn remove_moved(&mut self, moved: &HashSet<PathBuf>) {
        let Some(files) = &mut self.files else { return; };
        let mut removed = Vec::new();
        files.retain(|file| {
            if moved.contains(&file.path) {
                removed.push((file.path.clone(), file.created, file.modified));
                false
            } else {
                true
            }
        });
        for (path, created, modified) in removed {
            self.record_mutation(&path, None, created, modified);
        }
    }

    fn apply_undo(&mut self, changes: &file_undo::Changes) {
        let mut mutations = Vec::new();
        if let Some(files) = &mut self.files {
            let mut seen = HashSet::new();
            files.retain_mut(|file| {
                let path = changes.current_path(file.path.clone());
                if path.as_ref() != Some(&file.path) {
                    mutations.push((file.path.clone(), path.clone(), file.created, file.modified));
                }
                if let Some(path) = path {
                    file.path = path;
                    seen.insert(file.path.clone())
                } else {
                    false
                }
            });
        }
        for (from, to, created, modified) in mutations {
            self.record_mutation(&from, to.as_deref(), created, modified);
        }
        for change in changes.iter() {
            match change {
                file_undo::PathChange::Moved { to, .. } | file_undo::PathChange::Updated(to) => {
                    self.mutations.retain(|path, _| !path.starts_with(to));
                }
                _ => {}
            }
        }
    }

    fn reconcile(&mut self, files: &mut Vec<IndexedFile>) {
        let mut present: HashSet<_> = files.iter().map(|file| file.path.clone()).collect();
        files.retain_mut(|file| {
            let Some(mutation) = self.mutations.get(&file.path)
                .filter(|mutation| mutation.created == file.created && mutation.modified == file.modified)
            else { return true; };
            if let Some(path) = &mutation.replacement && present.insert(path.clone()) {
                file.path = path.clone();
                true
            } else {
                false
            }
        });
        self.view.marked.retain(|path| files.iter().any(|file| &file.path == path));
    }

    fn preferred_file(&self, path: Option<&Path>) -> Option<Target> {
        let wanted = path?;
        let index = self.files.as_ref()?.iter().position(|file| file.path == wanted)?;
        Some(Target::IndexedFile { index, action: HistoryAction::Open })
    }
    fn set_scope(&mut self, scope: Scope) -> bool {
        if self.scope != scope {
            self.scope = scope;
            self.files = None;
            true
        } else {
            false
        }
    }

    pub(super) fn entries(&self, loading: bool, announce_folder: bool) -> Vec<Entry> {
        let files = self.files.as_deref().unwrap_or_default();
        let mut entries: Vec<_> = files.iter().enumerate()
            .filter(|(_, file)| self.view.matches(&file.path))
            .map(|(index, file)| file.entry(index, announce_folder)).collect();
        if entries.is_empty() {
            entries.push(Entry {
                search_name: None,
                target: Target::IndexedStatus,
                label: if loading {
                    LOADING
                } else if self.view.filter.is_some() && !files.is_empty() {
                    "Brak plików pasujących do szybkiego filtru."
                } else {
                    "Brak plików w indeksie Windows."
                }.to_owned(),
            });
        }
        entries.extend([
            Entry { search_name: None, target: Target::OpenWatchedFolders, label: "Obserwowane foldery…".to_owned() },
            Entry { search_name: None, target: Target::FileResultFilters(None), label: "Szybkie filtry…".to_owned() },
            Entry { search_name: None, target: Target::FileResultCommands, label: "Operacje na wynikach…".to_owned() },
            Entry { search_name: None, target: Target::RefreshIndexedFiles, label: "Odśwież ostatnie pliki (F5)".to_owned() },
            Entry { search_name: None, target: Target::IndexedScope, label: "Zakres indeksu Windows…".to_owned() },
            Entry { search_name: None, target: Target::IndexedExclusions, label: EXCLUSIONS_COMMAND.to_owned() },
        ]);
        entries
    }

    pub(super) fn path(&self, index: usize) -> Option<&Path> {
        self.files.as_ref()?.get(index).map(|file| file.path.as_path())
    }

    pub(super) fn refresh(&self, window: HWND) -> io::Result<IndexRequest> {
        let (sender, receiver) = mpsc::channel();
        let cancel = Arc::new(AtomicBool::new(false));
        let worker_cancel = cancel.clone();
        let window = window as usize;
        let scope = self.scope.clone();
        let id = NEXT_REQUEST.fetch_add(1, Ordering::Relaxed);
        thread::Builder::new().spawn(move || {
            let result = cloud::query(&scope, &worker_cancel);
            if !worker_cancel.load(Ordering::Relaxed) && sender.send(result).is_ok() {
                unsafe { PostMessageW(window as HWND, RESULTS_READY, id, 0) };
            }
        })?;
        Ok(IndexRequest { receiver, cancel, id })
    }
}

pub(super) struct IndexRequest {
    receiver: Receiver<io::Result<Vec<IndexedFile>>>,
    cancel: Arc<AtomicBool>,
    pub(super) id: usize,
}

impl IndexRequest {
    pub(super) fn finish(self, snapshot: &mut Snapshot, selected: Option<Target>) -> io::Result<Option<Target>> {
        let mut preserve = selected;
        let mut files = self.receiver.try_recv().map_err(io::Error::other)??;
        snapshot.reconcile(&mut files);
        if let Some(Target::IndexedFile { index, .. }) = selected {
            preserve = snapshot.path(index).and_then(|path| {
                files.iter().position(|file| file.path == path)
                    .map(|index| Target::IndexedFile { index, action: HistoryAction::Open })
            });
        }
        snapshot.files = Some(files);
        Ok(preserve)
    }
}

impl Drop for IndexRequest {
    fn drop(&mut self) {
        self.cancel.store(true, Ordering::Relaxed);
    }
}

fn parse_rows(bytes: &[u8], scope: &Scope) -> Vec<IndexedFile> {
    let excluded: Vec<_> = scope.excluded_folders.iter().map(|path| folder_key(path)).collect();
    let mut seen = HashSet::new();
    let mut rows: Vec<IndexedFile> = bytes.split(|&byte| byte == b'\n')
        .filter_map(|line| serde_json::from_slice(line).ok())
        .filter(|file: &IndexedFile| {
            file.timestamp() > 0
                && file.path.is_absolute()
                && file.path.file_name().is_some()
                && file.attributes & FILE_ATTRIBUTE_DIRECTORY == 0
                && (scope.show_hidden || file.attributes & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM) == 0)
                && {
                    let path = index_path(&file.path).to_lowercase();
                    !excluded.iter().any(|folder| {
                        path.strip_prefix(folder).is_some_and(|tail| tail.starts_with('/'))
                    }) && seen.insert(path)
                }
        }).collect();
    rows.sort_unstable_by(|left, right| right.timestamp().cmp(&left.timestamp()).then_with(|| left.path.cmp(&right.path)));
    rows.truncate(LIMIT);
    rows
}

fn query_index(scope: &Scope, canceled: &AtomicBool) -> io::Result<Vec<IndexedFile>> {
    let system = std::env::var_os("SystemRoot").ok_or_else(|| io::Error::other("Brak folderu systemu Windows."))?;
    let exe = PathBuf::from(system).join(r"System32\WindowsPowerShell\v1.0\powershell.exe");
    let mut process = Command::new(exe)
        .args(["-NoLogo", "-NoProfile", "-NonInteractive", "-Command", QUERY])
        .env("AMIGAFM_OMIT_WORK", if scope.omit_work_files { "1" } else { "0" })
        .env("AMIGAFM_INDEX_WHERE", scope.checked_where_clause().map_err(io::Error::other)?)
        .creation_flags(CREATE_NO_WINDOW_FLAG)
        .stdin(Stdio::null()).stderr(Stdio::null()).stdout(Stdio::piped())
        .spawn()?;
    let stdout = process.stdout.take().unwrap();
    let read = thread::spawn(move || {
        let mut bytes = Vec::new();
        stdout.take(MAX_INDEX_OUTPUT + 1).read_to_end(&mut bytes)?;
        Ok::<_, io::Error>(bytes)
    });
    let deadline = Instant::now() + TIMEOUT;
    let result = loop {
        if canceled.load(Ordering::Relaxed) || Instant::now() >= deadline {
            break Err(io::Error::new(io::ErrorKind::TimedOut, "Indeks Windows nie odpowiedział."));
        }
        match process.try_wait() {
            Ok(Some(status)) if status.success() => break Ok(()),
            Ok(Some(_)) => break Err(io::Error::other("Nie można odczytać indeksu Windows.")),
            Ok(None) => thread::sleep(Duration::from_millis(20)),
            Err(error) => break Err(error),
        }
    };
    if result.is_err() {
        let _ = process.kill();
        let _ = process.wait();
    }
    let bytes = read.join().map_err(|_| io::Error::other("Przerwano odczyt indeksu Windows."))??;
    result?;
    if bytes.len() as u64 > MAX_INDEX_OUTPUT {
        return Err(io::Error::other("Indeks Windows zwrócił zbyt dużo danych."));
    }
    Ok(parse_rows(&bytes, scope))
}

impl AppState {
    fn recent_scope(&self, panel: usize) -> Scope {
        let mut scope = Scope::for_options(self.view_options, &self.settings.excluded_recent_folders);
        let mut roots = self.cloud_folders.recent_roots();
        if let Some(current) = self.panels[panel].current_dir_owned() {
            let path = folder_key(&current);
            if roots.iter().any(|root| path.starts_with(&(folder_key(root) + "/"))) {
                roots.insert(0, current);
            }
        }
        let mut seen = HashSet::new();
        roots.retain(|root| seen.insert(folder_key(root)));
        scope.cloud_roots = roots;
        scope
    }

    pub(super) unsafe fn show_changed_files(&mut self, panel: usize) {
        self.refresh_cloud_folders();
        self.indexed_recent.set_scope(self.recent_scope(panel));
        self.indexed_recent.view = ResultView::default();
        self.indexed_recent.mutations.clear();
        let mut refresh = true;
        let mut preferred = None;
        loop {
            let announcement = self.take_window_speech();
            let result = command_picker::show_indexed_recent(
                self.hwnd, &mut self.indexed_recent, refresh, preferred, &self.nvda,
                self.view_options,
                &self.settings.keyboard_shortcuts,
                &self.settings.quick_filters,
                self.file_undo.unavailable(),
                announcement.as_deref(),
            );
            refresh = self.indexed_recent.files.is_none();
            let (mut selection, position) = match result {
                Ok(result) => result,
                Err(error) => {
                    self.report_error(error);
                    return;
                }
            };
            if selection == Some(Target::FileResultCommands) {
                selection = match self.choose_indexed_command(&position) {
                    Ok(Some(command)) => Some(command),
                    result => {
                        if let Err(error) = result {
                            self.report_error(error);
                        }
                        preferred = position.focused.map(|index| Target::IndexedFile { index, action: HistoryAction::Open });
                        continue;
                    }
                };
            }
            match selection {
                Some(Target::FileResultCommand(command)) => {
                    let (next, rescan) = self.run_indexed_command(panel, command, &position);
                    preferred = next;
                    refresh |= rescan;
                }
                Some(Target::FileResultFilters(index)) => {
                    let path = index.and_then(|index| self.indexed_recent.path(index)).map(Path::to_path_buf);
                    if let Some(filter) = self.choose_file_result_filter(
                        path.as_deref(), self.indexed_recent.view.filter.is_some(), Mode::FileResultFilters { search: false },
                    ) {
                        let message = self.indexed_recent.view.apply_filter(filter).to_owned();
                        self.notify_in_next_window(message);
                    }
                    preferred = index.map(|index| Target::IndexedFile { index, action: HistoryAction::Open });
                }
                Some(Target::IndexedUnavailable) => {
                    if self.view_options.announce_history_views {
                        self.notify_in_next_window("Indeks Windows niedostępny. Otwieram obserwowane foldery.");
                    }
                    self.show_watched_changes(panel);
                    return;
                }
                Some(Target::OpenWatchedFolders) => {
                    self.show_watched_changes(panel);
                    return;
                }
                Some(Target::IndexedExclusions) => {
                    self.show_recent_file_preferences();
                    let scope = self.recent_scope(panel);
                    let changed = self.indexed_recent.set_scope(scope);
                    refresh |= changed;
                    preferred = Some(position.focused.filter(|_| !changed)
                        .map_or(Target::IndexedExclusions, |index| Target::IndexedFile { index, action: HistoryAction::Open }));
                }
                Some(Target::IndexedScope) => {
                    show_info_prompt(self.hwnd, "Zakres indeksu Windows", vec![
                        "Lista łączy wyniki indeksu Windows i dostępnych folderów chmur. W dużej chmurze otwórz wybrany folder w panelu i ponownie naciśnij Ctrl+Shift+H.".to_owned(),
                        "Kolejność wynika z dat utworzenia i modyfikacji plików.".to_owned(),
                        if self.view_options.omit_application_folders_from_recent {
                            "Foldery systemu i aplikacji są pomijane. Zmienisz to w Ustawieniach na karcie Ogólne."
                        } else {
                            "Indeks może zawierać foldery systemu i aplikacji. Zmienisz to w Ustawieniach na karcie Ogólne."
                        }.to_owned(),
                        "Obserwowane foldery pozwalają sprawdzać także inne lokalizacje.".to_owned(),
                        if self.settings.excluded_recent_folders.is_empty() {
                            "Nie ustawiono własnych wykluczeń. Możesz je zmienić w pozycji Wykluczone foldery.".to_owned()
                        } else {
                            format!("Własne wykluczone foldery: {}. Lista jest dostępna w pozycji Wykluczone foldery.", self.settings.excluded_recent_folders.0.len())
                        },
                    ], Some(&self.nvda));
                    preferred = Some(Target::IndexedScope);
                }
                Some(Target::IndexedFile { index, action }) => {
                    let Some(path) = self.indexed_recent.path(index).map(Path::to_path_buf)
                    else { continue; };
                    match action {
                        HistoryAction::Open if path.is_file() => {
                            if let Err(error) = self.open_and_record_local_file(&path) {
                                self.report_error(error);
                            }
                            return;
                        }
                        HistoryAction::ShowFolder if let Some(folder) = path.parent().filter(|folder| folder.is_dir()) => {
                            self.open_local_location(panel, folder.to_path_buf(), Some(path.clone()));
                            return;
                        }
                        _ => {
                            self.notify_in_next_window("Plik lub jego folder jest niedostępny.");
                            preferred = Some(Target::IndexedFile { index, action: HistoryAction::Open });
                        }
                    }
                }
                _ => return,
            }
        }
    }

    unsafe fn choose_indexed_command(&self, position: &ResultPosition) -> Result<Option<Target>, String> {
        self.choose_file_result_command(
            &position.files(Mode::IndexedRecent, |index| self.indexed_recent.path(index)),
            &self.indexed_recent.view.marked,
            Some((Entry { label: EXCLUSIONS_COMMAND.to_owned(), search_name: None, target: Target::IndexedExclusions },
                  "Wyklucz foldery i podfoldery z wyników indeksu Windows")),
        )
    }

    unsafe fn run_indexed_command(&mut self, panel: usize, command: ResultCommand, position: &ResultPosition) -> (Option<Target>, bool) {
        let snapshot = &mut self.indexed_recent;
        let entries = snapshot.files.as_deref().unwrap_or_default();
        let files = position.files(Mode::IndexedRecent, |index| entries.get(index).map(|file| file.path.as_path()));
        let mut focused = position.focused.and_then(|index| entries.get(index)).map(|file| file.path.clone());
        let action = command.prepare(&files, &mut snapshot.view.marked, clipboard_files::has_file_paths());
        let mut refresh = false;
        match self.run_file_result_action(panel, action) {
            ResultMutation::Renamed(_, destination) => {
                self.indexed_recent.renamed(position.focused.unwrap(), destination.clone());
                focused = Some(destination);
            }
            ResultMutation::Copied(copied) => self.indexed_recent.view.marked.retain(|path| !copied.contains(path)),
            ResultMutation::Moved(moved) => self.indexed_recent.remove_moved(&moved),
            ResultMutation::Undone(changes) => {
                self.indexed_recent.view.reconcile_undo(&mut focused, &changes);
                self.indexed_recent.apply_undo(&changes);
                refresh = !changes.is_empty();
            }
            ResultMutation::Focused(path) => focused = Some(path),
            ResultMutation::None => {}
        }
        (self.indexed_recent.preferred_file(focused.as_deref()), refresh)
    }

}

#[cfg(test)]
mod tests {
    use super::*;
    use super::super::quick_filters::FilterSelection;

    fn file(path: &str) -> IndexedFile {
        IndexedFile { path: PathBuf::from(path), created: 1, modified: 1, attributes: 0 }
    }

    #[test]
    fn file_index_urls_keep_real_windows_names_and_literal_punctuation() {
        assert_eq!(index_url_path("file:C:/Users/micha/Documents/Ł # i %20.txt").as_deref(),
            Some(Path::new(r"C:\Users\micha\Documents\Ł # i %20.txt")));
        assert_eq!(index_url_path("FILE:///D:/Próba.txt").as_deref(), Some(Path::new(r"D:\Próba.txt")));
        assert_eq!(index_url_path("file://serwer/udział/Próba.txt").as_deref(), Some(Path::new(r"\\serwer\udział\Próba.txt")));
        assert!(index_url_path("https://serwer/Próba.txt").is_none());
        assert!(index_url_path("file:Próba.txt").is_none());
    }

    #[test]
    fn exclusion_lines_accept_quoted_windows_paths_and_identify_bad_rows() {
        let view = ViewOptions { omit_application_folders_from_recent: false, ..Default::default() };
        let folders = ExcludedFolders::from_text(concat!(
            " \"D:/Archiwum O'Brien # %20\" \r\n",
            "\r\n",
            "d:\\archiwum o'brien # %20\r\n",
            "\\\\?\\UNC\\serwer\\udzial\\obejrzyj\r\n",
            "C:\\",
        ), view).unwrap();
        assert_eq!(folders.0, vec![
            PathBuf::from(r"D:\Archiwum O'Brien # %20"),
            PathBuf::from(r"\\serwer\udzial\obejrzyj"),
            PathBuf::from(r"C:\"),
        ]);
        assert_eq!(ExcludedFolders::from_text(&folders.text(), view).unwrap(), folders);
        assert_eq!(Scope::for_options(view, &folders).where_clause(), concat!(
            "SCOPE='file:' AND System.Kind <> 'folder' AND NOT SCOPE='file:D:/Archiwum O''Brien # %20'",
            " AND NOT SCOPE='file://serwer/udzial/obejrzyj' AND NOT SCOPE='file:C:/'",
        ));
        for invalid in ["tylko nazwa", "D:folder", "D:\\* ", "D:\\folder\\..\\inny", r"\\.\pipe\inna"] {
            let error = ExcludedFolders::from_text(&format!("C:\\Pierwszy\n\n{invalid}"), view).unwrap_err();
            assert!(error.starts_with("Wiersz 3."), "{error}");
        }
    }

    #[test]
    fn custom_exclusions_persist_and_remove_only_the_configured_tree_before_the_limit() {
        let empty = serde_json::from_str::<PersistedAppSettings>("{}").unwrap().into_runtime();
        assert!(empty.excluded_recent_folders.is_empty());
        let native = PersistedAppSettings {
            excluded_recent_folders: ExcludedFolders(vec![PathBuf::from(r"D:\Pobrane\Archiwum")]),
            ..Default::default()
        }.into_runtime();
        let json = serde_json::to_string(&persist_app_settings(&native).unwrap()).unwrap();
        let settings = serde_json::from_str::<PersistedAppSettings>(&json).unwrap().into_runtime();
        assert_eq!(settings.excluded_recent_folders, native.excluded_recent_folders);
        let scope = Scope::for_options(ViewOptions { omit_application_folders_from_recent: false, ..Default::default() }, &settings.excluded_recent_folders);
        let mut rows = Vec::new();
        for index in 0..=LIMIT {
            rows.push(serde_json::json!({"url":format!("file:d:/pobrane/ARCHIWUM/Podfolder/{index}.txt"), "created": 999, "modified": 999, "attributes": 32}).to_string());
        }
        rows.push(serde_json::json!({"url":"file:D:/Pobrane/Archiwum starsze/widoczny.txt", "created": 1, "modified": 1, "attributes": 32}).to_string());
        let visible = parse_rows(rows.join("\n").as_bytes(), &scope);
        assert_eq!(visible.len(), 1);
        assert_eq!(visible[0].path, Path::new(r"D:\Pobrane\Archiwum starsze\widoczny.txt"));
    }

    #[test]
    fn file_commands_share_keyboard_actions_and_refuse_hidden_selection() {
        let bindings = shortcut_bindings::Bindings::default();
        for (command, key, modifiers, label) in [
            (ResultCommand::ToggleMark, 0x20, Modifiers::NONE, "Spacja"),
            (ResultCommand::MarkVisible, b'A' as u16, Modifiers::CONTROL, "Ctrl+A"),
            (ResultCommand::Rename, 0x71, Modifiers::NONE, "F2"),
            (ResultCommand::CopyFiles, b'C' as u16, Modifiers::CONTROL, "Ctrl+C"),
            (ResultCommand::CopyToFolder, b'C' as u16, Modifiers::CONTROL_SHIFT, "Ctrl+Shift+C"),
            (ResultCommand::PasteToFolder, b'V' as u16, Modifiers::CONTROL_SHIFT, "Ctrl+Shift+V"),
        ] {
            assert_eq!(bindings.action_for_key(key, modifiers), Some(command.action()));
            assert!(bindings.labels(command.action()).contains(label));
            assert!(!command.label().is_empty());
        }
        assert!(ResultCommand::ALL.iter().all(|command| command.action() != PanelAction::ClipboardPaste));
        let snapshot = Snapshot {
            files: Some(vec![file(r"D:\A.txt"), file(r"D:\B.txt"), file(r"D:\C.txt")]),
            ..Default::default()
        };
        let mut marks = HashSet::new();
        let a = ResultPosition { focused: Some(0), visible: vec![0], ..Default::default() };
        let b = ResultPosition { focused: Some(1), visible: vec![1], ..Default::default() };
        let both = ResultPosition { focused: Some(2), visible: vec![0, 1, 2], ..Default::default() };
        assert_eq!(a.files(Mode::IndexedRecent, |i| snapshot.path(i)).change_marks(ResultCommand::ToggleMark, &mut marks), "Zaznaczono");
        assert_eq!(ResultCommand::CopyFiles.unavailable(&b.files(Mode::IndexedRecent, |i| snapshot.path(i)), &marks, false), Some(panel_filter::HIDDEN_MARKS_MESSAGE));
        assert!(b.files(Mode::IndexedRecent, |i| snapshot.path(i)).targets(&marks).is_empty());
        assert_eq!(ResultCommand::Rename.unavailable(&b.files(Mode::IndexedRecent, |i| snapshot.path(i)), &marks, false), None);
        assert_eq!(both.files(Mode::IndexedRecent, |i| snapshot.path(i)).targets(&marks), vec![PathBuf::from(r"D:\A.txt")]);
        b.files(Mode::IndexedRecent, |i| snapshot.path(i)).change_marks(ResultCommand::MarkVisible, &mut marks);
        assert_eq!(both.files(Mode::IndexedRecent, |i| snapshot.path(i)).targets(&marks), vec![PathBuf::from(r"D:\A.txt"), PathBuf::from(r"D:\B.txt")]);
        a.files(Mode::IndexedRecent, |i| snapshot.path(i)).change_marks(ResultCommand::ClearVisibleMarks, &mut marks);
        assert_eq!(both.files(Mode::IndexedRecent, |i| snapshot.path(i)).targets(&marks), vec![PathBuf::from(r"D:\B.txt")]);
        let empty = ResultPosition::default().files(Mode::IndexedRecent, |i| snapshot.path(i));
        assert!(ResultCommand::PasteToFolder.unavailable(&empty, &marks, false).is_some());
        assert_eq!(ResultCommand::PasteToFolder.unavailable(&empty, &marks, true), None);
    }

    #[test]
    fn renamed_and_moved_files_stay_consistent_while_the_index_catches_up() {
        let old = r"D:\stara nazwa.txt";
        let new = PathBuf::from(r"D:\nowa nazwa.txt");
        let mut snapshot = Snapshot {
            files: Some(vec![file(old)]),
            ..Default::default()
        };
        snapshot.change_marks(ResultCommand::ToggleMark, &ResultPosition { focused: Some(0), visible: vec![0], ..Default::default() });
        snapshot.renamed(0, new.clone());
        assert!(snapshot.view.marked.contains(snapshot.path(0).unwrap()));
        let (sender, receiver) = mpsc::channel();
        sender.send(Ok(vec![file(r"D:\inny.txt"), file(old)])).unwrap();
        let request = IndexRequest { receiver, cancel: Arc::new(AtomicBool::new(false)), id: 1 };
        let preferred = snapshot.preferred_file(Some(&new));
        let returned = request.finish(&mut snapshot, preferred).unwrap();
        assert!(returned == Some(Target::IndexedFile { index: 1, action: HistoryAction::Open }));
        assert_eq!(snapshot.path(1), Some(new.as_path()));
        assert!(snapshot.view.marked.contains(snapshot.path(1).unwrap()));
        let mut indexed = vec![file(old), file(new.to_str().unwrap())];
        snapshot.reconcile(&mut indexed);
        assert_eq!(indexed.len(), 1);
        snapshot.remove_moved(&HashSet::from([new.clone()]));
        let mut recreated = file(old);
        recreated.created = 2;
        let mut stale = vec![file(old), file(new.to_str().unwrap()), recreated];
        snapshot.reconcile(&mut stale);
        assert_eq!(stale.len(), 1);
        assert_eq!(stale[0].path, Path::new(old));
        assert_eq!(stale[0].created, 2);
        assert!(snapshot.view.marked.is_empty());
    }

    #[test]
    fn indexed_rows_are_deduplicated_in_recency_order_and_respect_hidden_files() {
        let rows = br#"
{"url":"file:D:/A/Utworzony.txt","created":200,"modified":100,"attributes":32}
{"url":"file:D:/B/Zmieniony.txt","created":150,"modified":300,"attributes":32}
{"url":"file:d:/b/zmieniony.txt","created":150,"modified":300,"attributes":32}
{"url":"file:D:/B/Ukryty.txt","created":999,"modified":999,"attributes":2}
{"url":"file:D:/B/Folder","created":999,"modified":999,"attributes":16}
{"url":"file:Empl.txt","created":999,"modified":999,"attributes":32}
"#;
        let visible = parse_rows(rows, &Scope::default());
        assert_eq!(visible.len(), 2);
        assert_eq!(visible[0].path, Path::new(r"D:\B\Zmieniony.txt"));
        assert_eq!(visible[1].timestamp(), 200);
        assert!(visible[0].entry(0, true).label.contains(r"Folder D:\B."));
        assert!(!visible[0].entry(0, false).label.contains(r"D:\B"));
        assert_eq!(parse_rows(rows, &Scope { show_hidden: true, ..Scope::default() }).len(), 3);
    }

    #[test]
    fn application_filter_controls_technical_directories() {
        let options = ViewOptions::default();
        let folders = ExcludedFolders::default();
        assert!(Scope::for_options(options, &folders).omit_work_files);
        assert!(!Scope::for_options(ViewOptions {
            omit_application_folders_from_recent: false, ..options
        }, &folders).omit_work_files);
    }

    #[test]
    fn application_folders_are_excluded_before_the_result_limit() {
        let scope = Scope {
            show_hidden: true,
            omit_work_files: true,
            cloud_roots: Vec::new(),
            excluded_folders: vec![PathBuf::from(r"D:\Dane O'Brien\AppData")],
        };
        assert_eq!(scope.where_clause(), "SCOPE='file:' AND System.Kind <> 'folder' AND NOT SCOPE='file:D:/Dane O''Brien/AppData'");
        let mut rows = Vec::new();
        for i in 0..LIMIT + 1 {
            rows.push(serde_json::json!({
                "url": format!("file:d:/dane o'brien/APPDATA/Local/plik{i}.txt"),
                "created": 999, "modified": 999, "attributes": 32,
            }).to_string());
        }
        rows.push(serde_json::json!({
            "url": "file:D:/Dane O'Brien/AppData poza systemem/notatka.txt",
            "created": 1, "modified": 1, "attributes": 32,
        }).to_string());
        let rows = rows.join("\n");
        let filtered = parse_rows(rows.as_bytes(), &scope);
        assert_eq!(filtered.len(), 1);
        assert_eq!(filtered[0].path, Path::new(r"D:\Dane O'Brien\AppData poza systemem\notatka.txt"));
        assert_eq!(parse_rows(rows.as_bytes(), &Scope::default()).len(), LIMIT);
        assert!(ViewOptions::default().omit_application_folders_from_recent);
        assert_eq!(index_path(Path::new(r"\\?\UNC\host\udział\Pliki")), "//host/udział/Pliki");
    }

    #[test]
    fn slots_filter_by_file_name_without_renumbering_index_entries() {
        let file = |path| IndexedFile { path: PathBuf::from(path), created: 1, modified: 1, attributes: 0 };
        let mut snapshot = Snapshot {
            files: Some(vec![file(r"D:\audio\nazwa.txt"), file(r"D:\dokumenty.txt\nagranie.MP3")]),
            ..Default::default()
        };
        let slots = quick_filters::Slots::default();
        let apply = slots.active_filter(2, snapshot.path(0)).unwrap();
        assert_eq!(snapshot.view.apply_filter(FilterSelection::Apply(apply)), "Audio");
        let entries = snapshot.entries(false, true);
        assert!(entries[0].target == Target::IndexedFile { index: 1, action: HistoryAction::Open });
        assert!(entries.iter().all(|row| row.search_name.as_deref() != Some("nazwa.txt")));
        assert!(entries.iter().any(|row| row.target == Target::IndexedScope));
        let apply = slots.active_filter(5, snapshot.path(0)).unwrap();
        snapshot.view.apply_filter(FilterSelection::Apply(apply));
        assert!(snapshot.entries(false, false)[0].target == Target::IndexedFile { index: 0, action: HistoryAction::Open });
        snapshot.view.apply_filter(FilterSelection::Clear);
        assert_eq!(snapshot.entries(false, false).iter().filter(|row| row.search_name.is_some()).count(), 2);
    }

    #[test]
    fn a_refresh_preserves_the_focused_file_by_path_after_its_row_changes() {
        let file = |path: &str| IndexedFile {
            path: PathBuf::from(path),
            created: 1,
            modified: 1,
            attributes: 0,
        };
        let mut snapshot = Snapshot {
            files: Some(vec![file(r"D:\stary.txt"), file(r"D:\wskazany.txt")]),
            ..Default::default()
        };
        let (sender, receiver) = mpsc::channel();
        sender.send(Ok(vec![file(r"D:\wskazany.txt"), file(r"D:\nowy.txt")])).unwrap();
        let request = IndexRequest { receiver, cancel: Arc::new(AtomicBool::new(false)), id: 1 };
        let preserved = request.finish(&mut snapshot, Some(Target::IndexedFile { index: 1, action: HistoryAction::Open })).unwrap();
        assert!(preserved == Some(Target::IndexedFile { index: 0, action: HistoryAction::Open }));
        assert_eq!(snapshot.path(0), Some(Path::new(r"D:\wskazany.txt")));
        snapshot.set_scope(Scope { show_hidden: true, ..Scope::default() });
        assert!(snapshot.path(0).is_none());
    }
}

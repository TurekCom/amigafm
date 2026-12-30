use std::collections::BTreeMap;

use windows::Win32::System::Com::{CoTaskMemFree, IDataObject};
use windows::Win32::UI::Shell::{
    ASSOC_FILTER_NONE, BHID_DataObject, IAssocHandler, IShellItem, SHAssocEnumHandlers,
    SHCreateItemFromParsingName,
};
use windows::core::{PCWSTR, PWSTR};
use windows_sys::Win32::Foundation::ERROR_CANCELLED;
use windows_sys::Win32::UI::Shell::{OAIF_EXEC, OPENASINFO, SHOpenWithDialog};

use super::*;
use command_picker::{Entry, Mode, Target};

#[derive(Clone, Default, Serialize, Deserialize)]
#[serde(default)]
pub(super) struct Rules(BTreeMap<String, Rule>);

#[derive(Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(transparent)]
pub(super) struct ExtensionGroups(Vec<Vec<String>>);

impl Default for ExtensionGroups {
    fn default() -> Self {
        Self(vec![vec!["md".into(), "markdown".into()]])
    }
}

impl ExtensionGroups {
    pub(super) fn from_text(text: &str) -> Result<Self, String> {
        let mut used = HashSet::new();
        let mut groups = Vec::new();
        for (index, line) in text.lines().enumerate() {
            if line.trim().is_empty() {
                continue;
            }
            let line_number = index + 1;
            let mut members = Vec::new();
            for raw in line.split(',') {
                let raw = raw.trim();
                let extension = raw.strip_prefix('.').unwrap_or(raw).to_lowercase();
                if extension.is_empty()
                    || extension.chars().any(|ch| {
                        ch.is_control() || ch.is_whitespace() || ".<>:\"/\\|?*".contains(ch)
                    })
                {
                    return Err(format!(
                        "Wiersz {line_number}. Wpisz rozszerzenia plików oddzielone przecinkiem, na przykład .md, .txt."
                    ));
                }
                if !used.insert(extension.clone()) {
                    return Err(format!(
                        "Wiersz {line_number}. Rozszerzenie .{extension} występuje już na liście."
                    ));
                }
                members.push(extension);
            }
            if members.len() < 2 {
                return Err(format!(
                    "Wiersz {line_number}. Wpisz co najmniej dwa rozszerzenia."
                ));
            }
            groups.push(members);
        }
        Ok(Self(groups))
    }

    pub(super) fn text(&self) -> String {
        self.0
            .iter()
            .map(|members| extension_labels(members))
            .collect::<Vec<_>>()
            .join("\r\n")
    }

    pub(super) fn validated(self) -> Self {
        Self::from_text(&self.text()).unwrap_or_default()
    }

    fn members(&self, extension: &str) -> Option<&[String]> {
        self.0
            .iter()
            .find(|group| group.iter().any(|member| member == extension))
            .map(Vec::as_slice)
    }

    fn key<'a>(&'a self, extension: &'a str) -> &'a str {
        self.members(extension)
            .and_then(|members| members.first())
            .map_or(extension, String::as_str)
    }

    fn type_label(&self, kind: &str) -> String {
        if kind.is_empty() {
            "pliki bez rozszerzenia".to_string()
        } else if let Some(members) = self.members(kind) {
            extension_labels(members)
        } else {
            format!(".{kind}")
        }
    }
}

fn extension_labels(extensions: &[String]) -> String {
    extensions
        .iter()
        .map(|extension| format!(".{extension}"))
        .collect::<Vec<_>>()
        .join(", ")
}

#[derive(Clone, Default, Serialize, Deserialize)]
#[serde(default)]
struct Rule {
    apps: Vec<Application>,
    editor: Option<AssignedApplication>,
    quick: Option<AssignedApplication>,
}

#[derive(Clone, Serialize, Deserialize)]
struct Application {
    name: String,
    #[serde(flatten)]
    target: ApplicationTarget,
}

#[derive(Clone, Serialize, Deserialize)]
#[serde(untagged)]
enum ApplicationTarget {
    Executable { executable: PathBuf },
    Registered { windows_handler: WindowsHandler },
}

#[derive(Clone, Serialize, Deserialize)]
struct WindowsHandler {
    extension: String,
    identity: String,
}

#[derive(Clone, Serialize, Deserialize)]
#[serde(untagged)]
enum AssignedApplication {
    Executable(PathBuf),
    Registered { windows_handler: WindowsHandler },
}

impl AssignedApplication {
    fn new(target: &ApplicationTarget) -> Self {
        match target {
            ApplicationTarget::Executable { executable } => Self::Executable(executable.clone()),
            ApplicationTarget::Registered { windows_handler } => Self::Registered {
                windows_handler: windows_handler.clone(),
            },
        }
    }

    fn matches(&self, target: &ApplicationTarget) -> bool {
        match (self, target) {
            (Self::Executable(path), ApplicationTarget::Executable { executable }) => {
                same_executable(path, executable)
            }
            (
                Self::Registered { windows_handler },
                ApplicationTarget::Registered {
                    windows_handler: candidate,
                },
            ) => windows_handler.matches(&candidate.identity),
            _ => false,
        }
    }
}

impl Application {
    fn executable(name: impl Into<String>, executable: PathBuf) -> Self {
        Self {
            name: name.into(),
            target: ApplicationTarget::Executable { executable },
        }
    }
}

impl ApplicationTarget {
    fn already_listed<'a>(&self, apps: impl IntoIterator<Item = &'a Application>) -> bool {
        let selected = AssignedApplication::new(self);
        apps.into_iter().any(|app| {
            selected.matches(&app.target)
                || match (self, &app.target) {
                    (Self::Executable { executable }, Self::Registered { windows_handler })
                    | (Self::Registered { windows_handler }, Self::Executable { executable }) => {
                        same_executable(executable, Path::new(&windows_handler.identity))
                    }
                    _ => false,
                }
        })
    }

    fn open(&self, path: &Path, groups: &ExtensionGroups) -> io::Result<()> {
        match self {
            Self::Executable { executable } => {
                if !executable.is_absolute() || !executable.is_file() {
                    return Err(io::Error::from(io::ErrorKind::NotFound));
                }
                let mut command = Command::new(executable);
                command.arg(path);
                if let Some(directory) = executable.parent() {
                    command.current_dir(directory);
                }
                command.spawn().map(|_| ())
            }
            Self::Registered { windows_handler } => windows_handler.open(path, groups),
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum Purpose {
    Once,
    Editor,
    Quick,
}

#[derive(Clone, Copy)]
enum Origin<'a> {
    Windows,
    Remote(&'a RemoteLocation),
    Archive(&'a ArchiveLocation, Option<u64>),
}

impl Purpose {
    fn picker(self) -> Mode {
        match self {
            Self::Once => Mode::OpenApplications,
            Self::Editor => Mode::ChooseEditor,
            Self::Quick => Mode::ChooseQuickApplication,
        }
    }

    fn shortcut(self) -> &'static str {
        match self {
            Self::Once => "otwieranie jednorazowe",
            Self::Editor => "edytor",
            Self::Quick => "szybka aplikacja",
        }
    }
}

impl Rule {
    fn assigned(&self, purpose: Purpose) -> Option<(usize, &Application)> {
        let assigned = match purpose {
            Purpose::Editor => self.editor.as_ref()?,
            Purpose::Quick => self.quick.as_ref()?,
            Purpose::Once => return None,
        };
        self.apps
            .iter()
            .enumerate()
            .find(|(_, app)| assigned.matches(&app.target))
    }

    fn assign(&mut self, purpose: Purpose, target: &ApplicationTarget) {
        match purpose {
            Purpose::Editor => self.editor = Some(AssignedApplication::new(target)),
            Purpose::Quick => self.quick = Some(AssignedApplication::new(target)),
            Purpose::Once => {}
        }
    }

    fn remove(&mut self, index: usize) {
        let removed = self.apps.remove(index);
        for assigned in [&mut self.editor, &mut self.quick] {
            if assigned
                .as_ref()
                .is_some_and(|assigned| assigned.matches(&removed.target))
            {
                *assigned = None;
            }
        }
    }

    fn change_executable(&mut self, index: usize, executable: PathBuf) -> Result<(), &'static str> {
        let ApplicationTarget::Executable { executable: previous } = &self.apps[index].target else {
            return Err("Wybierz aplikację zapisaną jako plik wykonywalny.");
        };
        if same_executable(previous, &executable) {
            return Ok(());
        }
        let target = ApplicationTarget::Executable { executable };
        let remaining = self
            .apps
            .iter()
            .enumerate()
            .filter_map(|(other, app)| (other != index).then_some(app));
        if target.already_listed(remaining) {
            return Err("Wybrany program jest już osobną pozycją na liście aplikacji.");
        }
        let assignment = AssignedApplication::new(&target);
        let old_target = std::mem::replace(&mut self.apps[index].target, target);
        for assigned in [&mut self.editor, &mut self.quick] {
            if assigned
                .as_ref()
                .is_some_and(|assigned| assigned.matches(&old_target))
            {
                *assigned = Some(assignment.clone());
            }
        }
        Ok(())
    }

    fn spoken_name(&self, app: &Application) -> String {
        let editor = self
            .editor
            .as_ref()
            .is_some_and(|assigned| assigned.matches(&app.target));
        let quick = self
            .quick
            .as_ref()
            .is_some_and(|assigned| assigned.matches(&app.target));
        match (editor, quick) {
            (true, true) => format!("{}, edytor i szybka aplikacja", app.name),
            (true, false) => format!("{}, edytor", app.name),
            (false, true) => format!("{}, szybka aplikacja", app.name),
            (false, false) => app.name.clone(),
        }
    }
}

fn file_extension(path: &Path) -> String {
    path.extension()
        .map(|value| value.to_string_lossy().to_lowercase())
        .unwrap_or_default()
}

fn same_executable(first: &Path, second: &Path) -> bool {
    first == second
        || first.to_string_lossy().to_lowercase() == second.to_string_lossy().to_lowercase()
}

impl WindowsHandler {
    fn matches(&self, identity: &str) -> bool {
        self.identity == identity || self.identity.to_lowercase() == identity.to_lowercase()
    }

    fn open(&self, path: &Path, groups: &ExtensionGroups) -> io::Result<()> {
        let _apartment = unsafe { ComApartment::new()? };
        let extension = file_extension(path);
        let fallback = (extension != self.extension
            && groups.key(&extension) == groups.key(&self.extension))
        .then_some(self.extension.as_str());
        let handler = std::iter::once(extension.as_str())
            .chain(fallback)
            .find_map(|extension| {
                shell_handlers(extension)
                    .into_iter()
                    .find_map(|(identity, handler)| self.matches(&identity).then_some(handler))
            })
            .ok_or_else(|| io::Error::from(io::ErrorKind::NotFound))?;
        let path = path_wide(path);
        unsafe {
            let item: IShellItem = SHCreateItemFromParsingName(PCWSTR(path.as_ptr()), None)
                .map_err(io::Error::other)?;
            let data: IDataObject = item
                .BindToHandler(None, &BHID_DataObject)
                .map_err(io::Error::other)?;
            handler.Invoke(&data).map_err(io::Error::other)
        }
    }
}

// Shell supplies these strings as ownership transfers allocated with CoTaskMemAlloc.
fn shell_string(value: PWSTR) -> Option<String> {
    if value.is_null() {
        return None;
    }
    let text = unsafe { value.to_string() }.ok();
    unsafe { CoTaskMemFree(Some(value.0.cast())) };
    text.filter(|text| !text.trim().is_empty())
}

fn shell_handlers(extension: &str) -> Vec<(String, IAssocHandler)> {
    if extension.is_empty() || extension.contains('\0') {
        return Vec::new();
    }
    let query = wide(&format!(".{extension}"));
    let Ok(items) = (unsafe { SHAssocEnumHandlers(PCWSTR(query.as_ptr()), ASSOC_FILTER_NONE) })
    else {
        return Vec::new();
    };
    let mut result = Vec::new();
    loop {
        let mut slot = [None];
        let mut fetched = 0;
        if unsafe { items.Next(&mut slot, Some(&mut fetched)) }.is_err() || fetched == 0 {
            break;
        }
        let Some(handler) = slot[0].take() else {
            break;
        };
        if let Some(identity) = unsafe { handler.GetName() }.ok().and_then(shell_string) {
            result.push((identity, handler));
        }
    }
    result
}

fn registered_applications(path: &Path) -> Vec<Application> {
    let Ok(_apartment) = (unsafe { ComApartment::new() }) else {
        return Vec::new();
    };
    let extension = file_extension(path);
    let mut apps = Vec::new();
    for (identity, handler) in shell_handlers(&extension) {
        let Some(name) = unsafe { handler.GetUIName() }.ok().and_then(shell_string) else {
            continue;
        };
        let name = name.trim();
        let target = ApplicationTarget::Registered {
            windows_handler: WindowsHandler {
                extension: extension.clone(),
                identity,
            },
        };
        if !target.already_listed(&apps) {
            apps.push(Application {
                name: name.to_string(),
                target,
            });
        }
    }
    apps.sort_by_cached_key(|app| app.name.to_lowercase());
    apps
}

fn known_applications() -> Vec<Application> {
    let system_root = std::env::var_os("SystemRoot").map(PathBuf::from);
    let program_folders: Vec<_> = ["ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"]
        .into_iter()
        .filter_map(std::env::var_os)
        .map(PathBuf::from)
        .collect();
    known_applications_in(system_root.as_deref(), &program_folders)
}

fn known_applications_in(system_root: Option<&Path>, program_folders: &[PathBuf]) -> Vec<Application> {
    let mut apps = Vec::new();
    let notepad = system_root.map(|root| root.join("System32").join("notepad.exe"));
    if let Some(executable) = notepad.filter(|path| path.is_absolute() && path.is_file()) {
        apps.push(Application::executable("Notatnik", executable));
    }
    for (name, possible_executables) in [
        ("EdSharp", &["EdSharp/EdSharp.exe"][..]),
        ("EdSharpNG", &["EdSharpNG/EdSharpNG.exe", "EdSharpNG/EdSharp.exe"][..]),
    ] {
        let executable = possible_executables.iter().find_map(|relative| {
            program_folders
                .iter()
                .filter(|root| root.is_absolute())
                .map(|root| root.join(relative))
                .find(|path| path.is_file())
        });
        if let Some(executable) = executable {
            apps.push(Application::executable(name, executable));
        }
    }
    apps
}

fn new_file_path(directory: &Path, input: &str) -> Result<PathBuf, &'static str> {
    let name = input.trim();
    validate_filename(name)?;
    let mut path = directory.join(name);
    if path.extension().is_none() {
        path.set_extension("txt");
    }
    Ok(path)
}

pub(super) fn validate_filename(name: &str) -> Result<(), &'static str> {
    if name.is_empty()
        || name.ends_with('.')
        || name.ends_with(' ')
        || name.chars().any(|ch| {
            ch.is_control() || matches!(ch, '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*')
        })
    {
        return Err("Podaj samą nazwę pliku z poprawnymi znakami");
    }
    let stem = name
        .split('.')
        .next()
        .unwrap_or("")
        .trim_end()
        .to_ascii_uppercase();
    if matches!(
        stem.as_str(),
        "CON" | "PRN" | "AUX" | "NUL" | "CONIN$" | "CONOUT$"
    ) || ["COM", "LPT"].iter().any(|prefix| {
        stem.strip_prefix(prefix)
            .is_some_and(|index| "123456789¹²³".contains(index) && index.chars().count() == 1)
    }) {
        return Err("Ta nazwa jest zarezerwowana przez Windows");
    }
    Ok(())
}

fn create_text_file(path: &Path) -> io::Result<Option<file_undo::UndoStep>> {
    file_creation::create(path, file_creation::Item::TextFile)
}

pub(super) const FOCUSED_FILE_REQUIRED: &str = "Ustaw fokus na pliku dostępnym dla Windows lub na serwerze";
pub(super) const SINGLE_FILE_REQUIRED: &str = "Wybierz jeden plik dostępny dla Windows lub na serwerze";
pub(super) const WINDOWS_FILE_REQUIRED: &str = "Wybierz jeden plik dostępny dla Windows";
const OPEN_WITH_REQUESTED: &str = "Otwieram systemowe okno „Otwórz za pomocą”";

fn show_native_application_picker(path: &Path) -> io::Result<()> {
    let _apartment = unsafe { ComApartment::new()? };
    let path = path_wide(path);
    // A shell picker can wait while Windows brings up its separate UI. Giving it
    // the file manager window would disable that window for the whole wait.
    let result = unsafe {
        SHOpenWithDialog(
            null_mut(),
            &OPENASINFO {
                pcszFile: path.as_ptr(),
                pcszClass: null(),
                oaifInFlags: OAIF_EXEC,
            },
        )
    };
    if result >= 0
        || result as u32 == 0x8000_4004
        || result as u32 == (0x8007_0000 | ERROR_CANCELLED)
    {
        Ok(())
    } else {
        Err(io::Error::other("Windows nie mógł otworzyć okna „Otwórz za pomocą”"))
    }
}

impl AppState {
    fn windows_file_panel(&self, panel_index: usize) -> Option<&PanelModel> {
        let panel = &self.panels[panel_index];
        (!matches!(
            panel.location,
            PanelLocation::Remote(_) | PanelLocation::Archive(_)
        )).then_some(panel)
    }

    // Menus, the palette and help ask about every command, so this trusts the list.
    // The command itself checks the disk with windows_file_present.
    pub(super) fn windows_file(&self, panel_index: usize) -> Option<PathBuf> {
        let panel = self.windows_file_panel(panel_index)?;
        let path = self.current_single_target(panel_index).ok()?;
        panel.selected_entry().into_iter().chain(panel.visible_entries())
            .find(|entry| entry.path.as_ref() == Some(&path))
            .is_some_and(|entry| entry.kind == EntryKind::File)
            .then_some(path)
    }

    pub(super) unsafe fn windows_file_present(&mut self, path: &Path, missing: &'static str) -> bool {
        let checked = path.to_path_buf();
        match run_read_only_worker(
            self.hwnd, "Sprawdzanie dostępności pliku", vec![display_name(path)], &self.nvda, move |_| checked.is_file(),
        ) {
            Ok(Some(true)) => return true,
            Ok(Some(false)) => self.notify(missing),
            Ok(None) => {}
            Err(error) => self.report_error(error),
        }
        false
    }

    pub(super) fn focused_windows_file(&self, panel_index: usize) -> Option<&Path> {
        let entry = self.windows_file_panel(panel_index)?.selected_entry()?;
        if entry.kind != EntryKind::File {
            return None;
        }
        entry.path.as_deref()
    }

    pub(super) fn application_file_path(&self, panel_index: usize, purpose: Purpose) -> Option<PathBuf> {
        let panel = &self.panels[panel_index];
        match &panel.location {
            PanelLocation::Remote(_) => {
                let path = self.virtual_application_entry(panel_index, purpose)?.path.as_ref()?;
                validate_filename(&display_name(path)).is_ok().then(|| path.clone())
            }
            PanelLocation::Archive(_) => {
                let path = self.virtual_application_entry(panel_index, purpose)?.path.as_ref()?;
                (seven_zip_executable().is_ok() && validate_filename(&archive_entry_name(path)).is_ok())
                    .then(|| path.clone())
            }
            _ if purpose == Purpose::Once => self.focused_windows_file(panel_index).map(Path::to_path_buf),
            _ => self.windows_file(panel_index),
        }
    }

    fn virtual_application_entry(&self, panel_index: usize, purpose: Purpose) -> Option<&PanelEntry> {
        let panel = &self.panels[panel_index];
        if purpose == Purpose::Once {
            return panel.selected_entry().filter(|entry| entry.kind == EntryKind::File);
        }
        let selected = self.current_single_target(panel_index).ok()?;
        panel.visible_entries().find(|entry| {
            entry.kind == EntryKind::File && entry.path.as_ref() == Some(&selected)
        })
    }

    pub(super) fn new_file_directory(&self, panel_index: usize) -> Option<&Path> {
        self.panels[panel_index].current_dir()
    }

    pub(super) unsafe fn show_windows_open_with(&mut self, panel_index: usize) {
        let Some(path) = self.windows_file(panel_index) else {
            return;
        };
        if self.windows_open_with.is_some() || !self.windows_file_present(&path, WINDOWS_FILE_REQUIRED) {
            return;
        }

        let (sender, receiver) = mpsc::channel();
        let owner = self.hwnd as usize;
        match thread::Builder::new().name("open-with".into()).spawn(move || {
            if sender.send(show_native_application_picker(&path)).is_ok() {
                unsafe { PostMessageW(owner as HWND, WM_OPEN_WITH_FINISHED, 0, 0) };
            }
        }) {
            Ok(_) => {
                self.windows_open_with = Some(receiver);
                self.notify(OPEN_WITH_REQUESTED);
            }
            Err(_) => self.notify("Nie można przygotować systemowego okna „Otwórz za pomocą”"),
        }
    }

    pub(super) fn finish_windows_open_with(&mut self) {
        let Some(result) = self
            .windows_open_with
            .as_ref()
            .and_then(|worker| worker.try_recv().ok())
        else {
            return;
        };
        self.windows_open_with = None;
        match result {
            Err(error) => self.notify(error.to_string()),
            Ok(()) if self.status_line == OPEN_WITH_REQUESTED
                || self.status_line.starts_with(command_context::WINDOWS_OPEN_WITH_IN_PROGRESS) =>
            {
                self.set_status("Zakończono wybór aplikacji");
            }
            Ok(()) => {}
        }
    }

    pub(super) unsafe fn open_file_in_application(&mut self, panel_index: usize, purpose: Purpose) {
        let Some(path) = self.application_file_path(panel_index, purpose) else {
            return;
        };
        let location = self.panels[panel_index].location.clone();
        let origin = match &location {
            PanelLocation::Remote(remote) => Origin::Remote(remote),
            PanelLocation::Archive(archive) => {
                let size = self.virtual_application_entry(panel_index, purpose).and_then(|entry| entry.size_bytes);
                Origin::Archive(archive, size)
            }
            _ => {
                let missing = if purpose == Purpose::Once { FOCUSED_FILE_REQUIRED } else { SINGLE_FILE_REQUIRED };
                if !self.windows_file_present(&path, missing) {
                    return;
                }
                Origin::Windows
            }
        };
        self.open_file_with_rule(&path, purpose, origin);
    }

    pub(super) unsafe fn edit_windows_file(&mut self, path: &Path) {
        self.open_file_with_rule(path, Purpose::Editor, Origin::Windows);
    }

    pub(super) unsafe fn create_text_file_for_panel(&mut self, panel_index: usize) {
        let Some(directory) = self.new_file_directory(panel_index).map(Path::to_path_buf) else {
            return;
        };
        let open_after_create = self.view_options.open_new_text_file;
        let mut initial = String::new();
        loop {
            let Some(name) = show_input_dialog_with_labels(
                self.hwnd,
                InputDialogLabels {
                    title: "Nowy plik tekstowy",
                    field: "Nazwa pliku",
                    instructions: Some("Bez rozszerzenia program dopisze .txt."),
                    accept: if open_after_create { "&Utwórz i edytuj" } else { "&Utwórz" },
                    cancel: "&Anuluj",
                },
                &initial,
                Some(&self.nvda),
            ) else {
                return;
            };
            let path = match new_file_path(&directory, &name) {
                Ok(path) => path,
                Err(error) => {
                    self.report_error(error);
                    initial = name;
                    continue;
                }
            };
            match create_text_file(&path) {
                Ok(undo) => {
                    self.file_undo.record(file_undo::Kind::CreateFile, undo.into_iter().collect(), 1);
                    let cleared = self.clear_filter_hiding(panel_index, &display_name(&path), EntryKind::File);
                    if let Err(error) = self.refresh_and_keep(panel_index, Some(&path)) {
                        self.report_error(error);
                    }
                    self.notify_named_item(format!("Utworzono {}", display_name(&path)), cleared);
                    if open_after_create {
                        self.open_file_with_rule(&path, Purpose::Editor, Origin::Windows);
                    }
                    return;
                }
                Err(error) if self.offer_admin_folder(panel_index, &error) => return,
                Err(error) => {
                    self.report_error(if error.kind() == io::ErrorKind::AlreadyExists {
                        "Plik o tej nazwie już istnieje. Podaj inną nazwę.".to_string()
                    } else {
                        format!("Nie udało się utworzyć pliku. {error}")
                    });
                    initial = name;
                }
            }
        }
    }

    unsafe fn open_file_with_rule(&mut self, path: &Path, purpose: Purpose, origin: Origin<'_>) {
        if matches!(origin, Origin::Windows) && purpose == Purpose::Editor
            && fs::metadata(path).is_ok_and(|metadata| metadata.permissions().readonly())
        {
            self.report_error("Plik jest tylko do odczytu");
            return;
        }
        let extension = file_extension(path);
        let groups = &self.settings.file_application_groups;
        let kind = groups.key(&extension).to_owned();
        let type_label = groups.type_label(&kind);
        let mut rule = self
            .settings
            .file_applications
            .0
            .get(&kind)
            .cloned()
            .unwrap_or_else(|| Rule {
                apps: known_applications(),
                ..Rule::default()
            });
        let mut missing = None;
        if let Some((index, app)) = rule.assigned(purpose) {
            match self.launch_associated_app(app, path, purpose, origin) {
                Ok(_) => return,
                Err(error) if error.kind() == io::ErrorKind::NotFound => {
                    missing = Some(index);
                    self.announce_missing_application(app);
                }
                Err(error) => {
                    self.report_application_error(app, error);
                    return;
                }
            }
        } else {
            self.notify(format!(
                "Typ pliku: {}. {}",
                type_label,
                purpose.shortcut()
            ));
        }
        loop {
            let mut rows: Vec<_> = rule
                .apps
                .iter()
                .enumerate()
                .map(|(index, app)| {
                    let mut label = rule.spoken_name(app);
                    if missing == Some(index) {
                        label.push_str(if matches!(app.target, ApplicationTarget::Executable { .. }) {
                            ", niedostępna, wskaż nową ścieżkę"
                        } else {
                            ", niedostępna"
                        });
                    }
                    Entry { search_name: None, target: Target::Choice(index), label }
                })
                .collect();
            let add = rows.len();
            rows.push(Entry {
                search_name: None,
                target: Target::Choice(add),
                label: "Dodaj aplikację…".to_string(),
            });
            rows.push(Entry {
                search_name: None,
                target: Target::Choice(add + 1),
                label: "Zarządzaj aplikacjami…".to_string(),
            });
            let Some(index) = self.choose_application_row(purpose.picker(), &rows) else {
                return;
            };
            if index == add {
                if self.add_application_to_rule(&mut rule, path)
                    && !self.save_application_rule(&kind, &rule)
                {
                    return;
                }
            } else if index == add + 1 {
                if self.manage_application_rule(&mut rule, path) {
                    if !self.save_application_rule(&kind, &rule) {
                        return;
                    }
                    missing = None;
                }
            } else if missing == Some(index)
                && matches!(rule.apps[index].target, ApplicationTarget::Executable { .. })
            {
                if self.change_application_executable(&mut rule, index) {
                    if !self.save_application_rule(&kind, &rule) {
                        return;
                    }
                    missing = None;
                }
            } else if let Some(app) = rule.apps.get(index) {
                match self.launch_associated_app(app, path, purpose, origin) {
                    Ok(true) => {
                        if purpose != Purpose::Once {
                            let target = app.target.clone();
                            rule.assign(purpose, &target);
                            self.save_application_rule(&kind, &rule);
                        }
                        return;
                    }
                    Ok(false) => return,
                    Err(error) if error.kind() == io::ErrorKind::NotFound => {
                        missing = Some(index);
                        self.announce_missing_application(app);
                    }
                    Err(error) => self.report_application_error(app, error),
                }
            }
        }
    }

    unsafe fn choose_application_row(&mut self, mode: Mode, rows: &[Entry]) -> Option<usize> {
        let announcement = self.take_window_speech();
        match command_picker::show_again_at(self.hwnd, mode, rows, None, &self.nvda, announcement.as_deref()) {
            Ok(Some(Target::Choice(index))) => Some(index),
            Ok(_) => None,
            Err(error) => {
                self.report_error(error);
                None
            }
        }
    }

    unsafe fn manage_application_rule(&mut self, rule: &mut Rule, path: &Path) -> bool {
        let choices = [
            "Dodaj aplikację…",
            "Przypisz edytor…",
            "Przypisz szybką aplikację…",
            "Usuń aplikację…",
            "Wyczyść przypisanie edytora",
            "Wyczyść przypisanie szybkiej aplikacji",
            "Zmień ścieżkę aplikacji…",
        ];
        let rows: Vec<_> = choices
            .iter()
            .enumerate()
            .filter(|(index, _)| match index {
                1..=3 => !rule.apps.is_empty(),
                4 => rule.editor.is_some(),
                5 => rule.quick.is_some(),
                6 => rule.apps.iter().any(|app| matches!(app.target, ApplicationTarget::Executable { .. })),
                _ => true,
            })
            .map(|(index, label)| Entry {
                search_name: None,
                target: Target::Choice(index),
                label: (*label).to_string(),
            })
            .collect();
        match self.choose_application_row(Mode::ConfigureApplications, &rows) {
            Some(0) => self.add_application_to_rule(rule, path),
            Some(4) => {
                rule.editor = None;
                true
            }
            Some(5) => {
                rule.quick = None;
                true
            }
            Some(operation @ (1..=3 | 6)) => {
                let rows: Vec<_> = rule
                    .apps
                    .iter()
                    .enumerate()
                    .filter(|(_, app)| operation != 6 || matches!(app.target, ApplicationTarget::Executable { .. }))
                    .map(|(index, app)| Entry {
                        search_name: None,
                        target: Target::Choice(index),
                        label: rule.spoken_name(app),
                    })
                    .collect();
                let Some(index) = self.choose_application_row(Mode::ConfigureApplications, &rows)
                else {
                    return false;
                };
                if operation == 6 {
                    return self.change_application_executable(rule, index);
                }
                let app = &rule.apps[index];
                if operation == 3 {
                    if !confirm_yes_no(
                        self.hwnd,
                        "Usuń aplikację",
                        format!("Usunąć aplikację {} z listy dla tego typu pliku?", app.name),
                        &self.nvda,
                    ) {
                        return false;
                    }
                    rule.remove(index);
                } else {
                    let purpose = if operation == 1 {
                        Purpose::Editor
                    } else {
                        Purpose::Quick
                    };
                    rule.assign(purpose, &app.target.clone());
                }
                true
            }
            _ => false,
        }
    }

    unsafe fn choose_application_executable(&mut self, title: &str) -> Option<PathBuf> {
        let executable = choose_file_dialog(self.hwnd, title, "")?;
        if !executable.is_absolute()
            || !executable
                .extension()
                .and_then(OsStr::to_str)
                .is_some_and(|ext| ext.eq_ignore_ascii_case("exe"))
        {
            self.report_error("Wybierz plik wykonywalny z rozszerzeniem .exe");
            return None;
        }
        Some(executable)
    }

    unsafe fn change_application_executable(&mut self, rule: &mut Rule, index: usize) -> bool {
        let title = format!("Wskaż nowy plik wykonywalny dla {}", rule.apps[index].name);
        let Some(executable) = self.choose_application_executable(&title) else {
            return false;
        };
        match rule.change_executable(index, executable) {
            Ok(()) => true,
            Err(error) => {
                self.report_error(error);
                false
            }
        }
    }

    unsafe fn add_application_to_rule(&mut self, rule: &mut Rule, path: &Path) -> bool {
        let mut candidates = Vec::new();
        let mut used_names: HashSet<_> = rule
            .apps
            .iter()
            .map(|app| app.name.to_lowercase())
            .collect();
        for mut app in registered_applications(path) {
            if app.target.already_listed(&rule.apps) {
                continue;
            }
            let original = app.name.clone();
            if used_names.contains(&original.to_lowercase()) {
                app.name = format!("{original} (Windows)");
                let mut suffix = 2;
                while used_names.contains(&app.name.to_lowercase()) {
                    app.name = format!("{original} (Windows, {suffix})");
                    suffix += 1;
                }
            }
            used_names.insert(app.name.to_lowercase());
            candidates.push(app);
        }
        for app in known_applications() {
            if !app.target.already_listed(&rule.apps)
                && !app.target.already_listed(&candidates)
                && used_names.insert(app.name.to_lowercase())
            {
                candidates.push(app);
            }
        }
        let mut rows: Vec<_> = candidates
            .iter()
            .enumerate()
            .map(|(index, app)| Entry {
                search_name: None,
                target: Target::Choice(index),
                label: if matches!(app.target, ApplicationTarget::Registered { .. }) {
                    format!("{}, z listy Windows", app.name)
                } else {
                    app.name.clone()
                },
            })
            .collect();
        let browse = rows.len();
        rows.push(Entry {
            search_name: None,
            target: Target::Choice(browse),
            label: "Wskaż plik wykonywalny…".to_string(),
        });
        let Some(index) = self.choose_application_row(Mode::AddApplication, &rows) else {
            return false;
        };
        let app = if index == browse {
            let Some(executable) =
                self.choose_application_executable("Wybierz plik wykonywalny aplikacji")
            else {
                return false;
            };
            let target = ApplicationTarget::Executable {
                executable: executable.clone(),
            };
            if target.already_listed(&rule.apps) {
                self.notify_in_next_window("Ta aplikacja jest już na liście");
                return false;
            }
            let default = executable.file_stem().unwrap_or_default().to_string_lossy();
            let Some(name) = show_input_dialog(
                self.hwnd,
                "Dodaj aplikację",
                "Nazwa aplikacji na liście",
                &default,
                Some(&self.nvda),
            ) else {
                return false;
            };
            let name = name.trim();
            if name.is_empty() {
                self.report_error("Nazwa aplikacji jest wymagana");
                return false;
            }
            Application {
                name: name.to_string(),
                target,
            }
        } else {
            candidates.remove(index)
        };
        if rule
            .apps
            .iter()
            .any(|existing| existing.name.eq_ignore_ascii_case(&app.name))
        {
            self.report_error("Wybierz inną nazwę. Ta nazwa aplikacji jest już na liście.");
            return false;
        }
        self.notify(format!("Dodano {}", app.name));
        rule.apps.push(app);
        true
    }

    fn save_application_rule(&mut self, kind: &str, rule: &Rule) -> bool {
        let previous = self
            .settings
            .file_applications
            .0
            .insert(kind.to_string(), rule.clone());
        if let Err(error) = self.save_settings() {
            let rules = &mut self.settings.file_applications.0;
            if let Some(previous) = previous {
                rules.insert(kind.to_string(), previous);
            } else {
                rules.remove(kind);
            }
            self.report_error(format!(
                "Nie udało się zapisać ustawienia aplikacji. {error}"
            ));
            return false;
        }
        true
    }

    unsafe fn launch_associated_app(
        &mut self, app: &Application, path: &Path, purpose: Purpose, origin: Origin<'_>,
    ) -> io::Result<bool> {
        if !matches!(origin, Origin::Windows)
            && let ApplicationTarget::Executable { executable } = &app.target
            && (!executable.is_absolute() || !executable.is_file())
        {
            return Err(io::Error::from(io::ErrorKind::NotFound));
        }
        if let Origin::Remote(remote) = origin
            && remote_edit::supports(&remote.resource, path)
        {
            let groups = self.settings.file_application_groups.clone();
            let Some(result) = self.open_webdav_edit_with(remote.resource.clone(), path.to_path_buf(), |copy| {
                app.target.open(copy, &groups)
            }) else {
                return Ok(false);
            };
            result?;
            // A message about a newer version on the server can still be read.
            self.notify_non_interrupting(format!("Otwieram {} w aplikacji {}", display_name(path), app.name));
            return Ok(true);
        }
        if matches!(origin, Origin::Windows) {
            app.target.open(path, &self.settings.file_application_groups)?;
            self.record_local_file_open(path);
            self.notify(format!("Otwieram {} w aplikacji {}", display_name(path), app.name));
            return Ok(true);
        }

        let destination = if purpose == Purpose::Editor {
            let (folder, title, instructions) = match origin {
                Origin::Archive(archive, _) => (
                    archive.archive_path.parent().map(Path::to_path_buf),
                    "Zapisz kopię z archiwum",
                    "Podaj wolną ścieżkę do edycji kopii. Edytor zapisuje zmiany w tej kopii.",
                ),
                Origin::Remote(_) => (
                    self.panels[1 - self.active_panel].current_dir_owned().or_else(|| {
                        panel_navigation::windows_folder(&windows::Win32::UI::Shell::FOLDERID_Downloads).ok()
                    }),
                    "Zapisz lokalną kopię z serwera",
                    "Podaj wolną ścieżkę do edycji kopii. Zmiany zapisują się w lokalnym pliku.",
                ),
                Origin::Windows => unreachable!(),
            };
            let initial = folder.map_or_else(|| PathBuf::from(display_name(path)), |folder| folder.join(display_name(path)));
            let Some(destination) = self.choose_application_edit_copy(path, &initial, title, instructions) else {
                return Ok(false);
            };
            Some(destination)
        } else {
            None
        };
        let copy = match origin {
            Origin::Archive(archive, size) => self.prepare_archive_copy(&archive.archive_path, path, size, destination),
            Origin::Remote(remote) => self.prepare_remote_application_copy(remote.clone(), path, destination, None),
            Origin::Windows => unreachable!(),
        };
        let Some(copy) = copy else {
            return Ok(false);
        };
        app.target.open(&copy, &self.settings.file_application_groups)?;
        let label = if purpose == Purpose::Editor {
            self.record_local_file_open(&copy);
            format!("kopię do edycji {}", display_name(&copy))
        } else {
            format!("tymczasową kopię {}", display_name(path))
        };
        self.notify(format!("Otwieram {label} w aplikacji {}", app.name));
        Ok(true)
    }

    unsafe fn choose_application_edit_copy(
        &mut self, item: &Path, suggested_path: &Path, title: &str, instructions: &str,
    ) -> Option<PathBuf> {
        let mut initial = suggested_path.display().to_string();
        let mut reason = None;
        loop {
            let value = show_input_dialog_again(
                self.hwnd,
                InputDialogLabels {
                    title,
                    field: "Pełna ścieżka kopii",
                    instructions: Some(instructions),
                    accept: "&Zapisz kopię i otwórz",
                    cancel: "&Anuluj",
                },
                &initial,
                Some(&self.nvda),
                reason.take(),
            )?;
            let destination = PathBuf::from(value.trim());
            let filename = destination.file_name().and_then(OsStr::to_str).unwrap_or_default();
            if !destination.is_absolute()
                || !destination.parent().is_some_and(Path::is_dir)
                || validate_filename(filename).is_err()
            {
                reason = Some("Podaj pełną ścieżkę kopii w istniejącym folderze.");
            } else if file_extension(&destination) != file_extension(item) {
                reason = Some("Zachowaj rozszerzenie pliku źródłowego.");
            } else {
                match transfer_io::path_exists(&destination) {
                    Ok(false) => return Some(destination),
                    Ok(true) => reason = Some("Plik docelowy już istnieje. Podaj inną ścieżkę."),
                    Err(error) => self.report_error(error),
                }
            }
            initial = value;
        }
    }

    fn report_application_error(&mut self, app: &Application, error: io::Error) {
        self.report_error(format!("Nie udało się uruchomić aplikacji {}. {error}", app.name));
    }

    fn announce_missing_application(&mut self, app: &Application) {
        let options = if matches!(app.target, ApplicationTarget::Executable { .. }) {
            "Wskaż ją na liście, aby podać nową ścieżkę, lub wybierz inną aplikację."
        } else {
            "Wybierz inną aplikację z listy."
        };
        self.notify(format!("Aplikacja {} jest niedostępna. {options}", app.name));
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn offers_edsharpng_with_the_current_or_legacy_executable_name() {
        let folder = unique_temp_file_path("AmigaFmTests", "installed-editors").unwrap();
        let programs = [folder.clone()];
        let legacy = folder.join("EdSharpNG").join("EdSharp.exe");
        let current = legacy.with_file_name("EdSharpNG.exe");
        fs::create_dir_all(legacy.parent().unwrap()).unwrap();

        assert!(known_applications_in(None, &programs).is_empty());
        fs::write(&legacy, []).unwrap();
        let apps = known_applications_in(None, &programs);
        assert_eq!(apps.len(), 1);
        assert_eq!(apps[0].name, "EdSharpNG");
        assert!(matches!(
            &apps[0].target,
            ApplicationTarget::Executable { executable } if executable == &legacy
        ));

        fs::write(&current, []).unwrap();
        let apps = known_applications_in(None, &programs);
        assert_eq!(apps.len(), 1);
        assert!(matches!(
            &apps[0].target,
            ApplicationTarget::Executable { executable } if executable == &current
        ));

        fs::remove_file(legacy).unwrap();
        assert_eq!(known_applications_in(None, &programs).len(), 1);
        fs::remove_file(current).unwrap();
        fs::remove_dir(folder.join("EdSharpNG")).unwrap();
        fs::remove_dir(folder).unwrap();
    }

    #[test]
    fn rule_keeps_independent_editor_and_quick_app_when_serialized() {
        let mut rule = Rule {
            apps: vec![
                Application::executable("Notatnik", PathBuf::from(r"C:\Windows\notepad.exe")),
                Application::executable(
                    "EdSharp",
                    PathBuf::from(r"C:\Program Files\EdSharp\EdSharp.exe"),
                ),
            ],
            ..Rule::default()
        };
        rule.assign(Purpose::Editor, &rule.apps[0].target.clone());
        rule.assign(Purpose::Quick, &rule.apps[1].target.clone());
        let stored = serde_json::to_string(&rule).unwrap();
        let mut reloaded: Rule = serde_json::from_str(&stored).unwrap();
        assert_eq!(reloaded.assigned(Purpose::Editor).unwrap().1.name, "Notatnik");
        assert_eq!(reloaded.assigned(Purpose::Quick).unwrap().1.name, "EdSharp");
        assert_eq!(reloaded.spoken_name(&reloaded.apps[0]), "Notatnik, edytor");
        reloaded.remove(0);
        assert!(reloaded.assigned(Purpose::Editor).is_none());
        assert_eq!(reloaded.assigned(Purpose::Quick).unwrap().1.name, "EdSharp");
    }

    #[test]
    fn registered_applications_coexist_with_legacy_assignments() {
        let old_json = r#"{
            "apps": [{"name": "EdSharp", "executable": "C:\\Editors\\EdSharp.exe"}],
            "editor": "C:\\Editors\\EdSharp.exe"
        }"#;
        let mut rule: Rule = serde_json::from_str(old_json).unwrap();
        let registered = Application {
            name: "Notatnik".into(),
            target: ApplicationTarget::Registered {
                windows_handler: WindowsHandler {
                    extension: "md".into(),
                    identity: "Fixture.Notepad!App".into(),
                },
            },
        };
        assert!(!registered.target.already_listed(&rule.apps));
        rule.assign(Purpose::Quick, &registered.target);
        rule.apps.push(registered);
        assert!(rule.apps[1].target.already_listed(&rule.apps));
        let serialized = serde_json::to_value(&rule).unwrap();
        assert_eq!(serialized["editor"], r"C:\Editors\EdSharp.exe");
        assert_eq!(
            serialized["quick"]["windows_handler"]["identity"],
            "Fixture.Notepad!App"
        );
        let mut restored: Rule = serde_json::from_value(serialized).unwrap();
        assert_eq!(restored.assigned(Purpose::Editor).unwrap().1.name, "EdSharp");
        assert_eq!(
            restored.spoken_name(restored.assigned(Purpose::Quick).unwrap().1),
            "Notatnik, szybka aplikacja"
        );
        restored.remove(1);
        assert!(restored.assigned(Purpose::Quick).is_none());
    }

    #[test]
    fn changing_an_executable_keeps_its_name_and_both_assignments() {
        let existing = PathBuf::from(r"C:\Edytory\Inny.exe");
        let replacement = PathBuf::from(r"C:\Nowe edytory\Zażółć.exe");
        let app = Application::executable("Mój edytor", PathBuf::from(r"C:\Edytory\Zażółć.exe"));
        let assignment = AssignedApplication::new(&app.target);
        let mut rule = Rule {
            apps: vec![app, Application::executable("Inny edytor", existing.clone())],
            editor: Some(assignment.clone()),
            quick: Some(assignment),
        };
        assert!(rule.change_executable(0, existing).is_err());
        assert_eq!(rule.assigned(Purpose::Editor).unwrap().0, 0);
        rule.change_executable(0, replacement).unwrap();
        let stored = serde_json::to_value(rule).unwrap();
        assert_eq!(stored["apps"][0]["name"], "Mój edytor");
        assert_eq!(stored["apps"][0]["executable"], r"C:\Nowe edytory\Zażółć.exe");
        assert_eq!(stored["editor"], stored["apps"][0]["executable"]);
        assert_eq!(stored["quick"], stored["apps"][0]["executable"]);
        assert_eq!(stored["apps"][1]["executable"], r"C:\Edytory\Inny.exe");
    }

    #[test]
    fn older_settings_group_markdown_and_distinguish_extensionless_files() {
        let persisted: PersistedAppSettings = serde_json::from_str("{}").unwrap();
        let groups = persisted.file_application_groups;
        assert_eq!(groups.key(&file_extension(Path::new("notatka.MD"))), "md");
        assert_eq!(groups.key("markdown"), "md");
        assert_eq!(groups.key("txt"), "txt");
        assert_eq!(groups.key(&file_extension(Path::new("README"))), "");
    }

    #[test]
    fn configured_groups_preserve_independent_rules_and_survive_serialization() {
        let rules: Rules = serde_json::from_str(r#"{
          "md": {"apps": [{"name": "Pierwszy", "executable": "C:\\Pierwszy.exe"}]},
          "txt": {"apps": [{"name": "Drugi", "executable": "C:\\Drugi.exe"}]}
        }"#).unwrap();
        let groups = ExtensionGroups::from_text(".MD, .markdown, TXT\r\n .yaml, .yml").unwrap();
        let json = serde_json::to_string(&groups).unwrap();
        let restored: ExtensionGroups = serde_json::from_str(&json).unwrap();
        let restored = restored.validated();
        assert!(groups == restored);
        assert_eq!(restored.text(), ".md, .markdown, .txt\r\n.yaml, .yml");
        assert_eq!(restored.type_label("txt"), ".md, .markdown, .txt");
        assert_eq!(restored.key("yml"), "yaml");
        assert_eq!(rules.0[restored.key("txt")].apps[0].name, "Pierwszy");
        let separate = ExtensionGroups::from_text(".md, .markdown").unwrap();
        assert_eq!(rules.0[separate.key("txt")].apps[0].name, "Drugi");
        let all_separate = ExtensionGroups::from_text("").unwrap();
        assert_eq!(all_separate.key("markdown"), "markdown");
    }

    #[test]
    fn configured_groups_reject_duplicates_incomplete_lists_and_paths() {
        for value in [
            ".md, .MD",
            ".md, .txt\n.yaml, TXT",
            ".md",
            ".md,",
            ".md, .",
            ".md, C:\\folder",
            ".tar.gz, .zip",
        ] {
            assert!(ExtensionGroups::from_text(value).is_err(), "{value}");
        }
    }

    #[test]
    fn new_file_names_default_to_text_and_cannot_escape_the_active_folder() {
        let directory = Path::new(r"C:\Projekty");
        assert_eq!(
            new_file_path(directory, "Zażółć").unwrap(),
            directory.join("Zażółć.txt")
        );
        assert_eq!(
            new_file_path(directory, "Plan.md").unwrap(),
            directory.join("Plan.md")
        );
        for invalid in [
            r"..\outside.txt",
            r"C:\outside.txt",
            "folder/file.md",
            "data.txt:stream",
            ".",
            "NUL.txt",
            "COM¹",
        ] {
            assert!(new_file_path(directory, invalid).is_err(), "{invalid}");
        }
    }

    #[test]
    fn creation_leaves_an_existing_file_intact() {
        let path = std::env::temp_dir().join(format!(
            "amiga-fm-new-file-{}-{}.txt",
            std::process::id(),
            SystemTime::now()
                .duration_since(UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        create_text_file(&path).unwrap();
        fs::write(&path, b"preserve").unwrap();
        assert_eq!(
            create_text_file(&path).err().unwrap().kind(),
            io::ErrorKind::AlreadyExists
        );
        assert_eq!(fs::read(&path).unwrap(), b"preserve");
        fs::remove_file(path).unwrap();
    }
}

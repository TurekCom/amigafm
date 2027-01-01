use windows::Win32::System::Com::{CLSCTX_INPROC_SERVER, CoCreateInstance};
use windows::Win32::UI::Accessibility::{
    CLSID_AccPropServices, IAccPropServices, Name_Property_GUID, NotifyWinEvent, PROPID_ACC_NAME,
};
use windows::core::PCWSTR;
use windows_sys::Win32::Graphics::Gdi::DEFAULT_GUI_FONT;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_ESCAPE, VK_RETURN, VK_TAB};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    BM_GETCHECK, BS_AUTOCHECKBOX, CB_SHOWDROPDOWN, CHILDID_SELF, CREATESTRUCTW,
    EVENT_OBJECT_VALUECHANGE, IsChild, IsWindow, OBJID_CLIENT, WM_SETFONT, WS_HSCROLL,
};

use super::audio_conversion::{self, AudioFormat, AudioInfo, Engine};
use super::document_preview::{self, ConversionTarget, Format};
use super::image_conversion::{self, ImageFormat};
use super::media_window::read_prefix;
use super::text_decoding::{Decoded, decode};
use super::{transfer_io::WorkingFile, *};

const CLASS: &str = "AmigaFmDocumentConversion";
const FORMAT_LABEL: &str = "Format docelowy";
const FOLDER_LABEL: &str = "Zapisz w";
const KEEP_BOTH_ID: i32 = 3710;
const FORMAT_ID: i32 = 3711;
const ENCODING_ID:i32=3713;
const ENDING_ID:i32=3714;
use crate::polish_text::{Eol, Legacy};
#[derive(Clone, Copy, Default)]
struct TextOutput {
    encoding: usize,
    ending: usize,
}
impl TextOutput {
    fn labels() -> Vec<&'static str> {
        ["UTF-8 bez BOM", "UTF-8 z BOM", "UTF-16 LE z BOM", "UTF-16 BE z BOM"]
            .into_iter()
            .chain(Legacy::ALL.into_iter().map(Legacy::label))
            .collect()
    }
    fn endings() -> Vec<&'static str> {
        std::iter::once("Układ konwertera")
            .chain(Eol::ALL.into_iter().map(Eol::label))
            .collect()
    }
    fn encode(self, mut text: String) -> io::Result<Vec<u8>> {
        if self.ending > 0 {
            let style = *Eol::ALL
                .get(self.ending - 1)
                .ok_or_else(|| io::Error::other("Wybierz końce wierszy."))?;
            text = Eol::convert(&text, &[], style);
        }
        let bytes = match self.encoding {
            0 => text.into_bytes(),
            1 => [b"\xef\xbb\xbf" as &[u8], text.as_bytes()].concat(),
            2 | 3 => std::iter::once(0xfeff)
                .chain(text.encode_utf16())
                .flat_map(|u| {
                    if self.encoding == 2 {
                        u.to_le_bytes()
                    } else {
                        u.to_be_bytes()
                    }
                })
                .collect(),
            i => Legacy::ALL
                .get(i - 4)
                .and_then(|p| p.encode(&text))
                .ok_or_else(|| io::Error::other("Wybrane kodowanie nie zachowa wszystkich znaków. Wybierz UTF-8."))?,
        };
        Ok(bytes)
    }
}
fn text_target(t: ConversionTarget) -> bool {
    matches!(t, ConversionTarget::PlainText | ConversionTarget::Markdown)
}

const FOLDER_ID: i32 = 3712;
const SUPPORTED: &str = "Wybierz do konwersji obsługiwane dokumenty, nagrania lub obrazy.";
const UNSUPPORTED_FORMAT: &str = "Format źródłowy wybranego pliku nie jest obsługiwany przez konwerter.";
const MIXED_TYPES: &str = "Do konwersji wybierz pliki jednego rodzaju: dokumenty, nagrania albo obrazy.";
const PLAYLIST_SOURCE: &str = "Zaznaczenie zawiera playlistę. Do konwersji wybierz plik z nagraniem.";

enum Origin {
    Local,
    Archive(PathBuf),
    Remote(Box<RemoteLocation>),
}

struct SourceFile {
    path: PathBuf,
    size: Option<u64>,
    preview_copy: Option<Arc<WorkingFile>>,
}

impl Origin {
    fn for_location(location: &PanelLocation) -> Result<Self, &'static str> {
        match location {
            PanelLocation::Filesystem(_) => Ok(Self::Local),
            PanelLocation::Archive(archive) => {
                if seven_zip_executable().is_err() { return Err(ARCHIVE_REQUIRES_7ZIP); }
                Ok(Self::Archive(archive.archive_path.clone()))
            }
            PanelLocation::Remote(remote) => Ok(Self::Remote(Box::new(remote.clone()))),
            _ => Err(SUPPORTED),
        }
    }

    fn materialize(&self, source: &SourceFile, canceled: &Arc<AtomicBool>) -> io::Result<WorkingFile> {
        check_summary_canceled(canceled)?;
        if let Some(copy) = &source.preview_copy {
            return Ok(WorkingFile { path: copy.path.clone(), temporary: false });
        }
        match self {
            Self::Local => Ok(WorkingFile { path: source.path.clone(), temporary: false }),
            Self::Archive(archive) => {
                let extension = source.path.extension().and_then(OsStr::to_str).unwrap_or("bin");
                let file = WorkingFile {
                    path: unique_temp_file_path("AmigaFmConversion", &format!("zrodlo.{extension}"))?,
                    temporary: true,
                };
                extract_archive_copy(archive, &source.path, source.size, &file.path, canceled)?;
                Ok(file)
            }
            Self::Remote(remote) => {
                let file = WorkingFile {
                    path: download_remote_file_to_temp_for_preview(remote, &source.path, canceled.clone())?,
                    temporary: true,
                };
                if !matches!(remote.resource.protocol, NetworkProtocol::Http | NetworkProtocol::Https)
                    && let Some(size) = source.size.filter(|size| *size > 0)
                    && fs::metadata(&file.path)?.len() != size
                {
                    return Err(io::Error::other("Rozmiar pobranego pliku różni się od bieżącej listy. Odśwież panel."));
                }
                Ok(file)
            }
        }
    }
}

enum OutputFolder {
    Sources,
    Windows { name: &'static str, path: PathBuf },
    TypePath,
}

impl OutputFolder {
    fn label(&self) -> String {
        match self {
            Self::Sources => "Obok źródeł".to_owned(),
            Self::Windows { name, path } => format!("{name}: {}", path.display()),
            Self::TypePath => "Wpisz ścieżkę folderu…".to_owned(),
        }
    }
}

enum TargetOptions {
    Known(Vec<ConversionTarget>),
    InspectAudio,
}

fn target_options<'a>(
    paths: impl IntoIterator<Item = &'a Path>,
    local: bool,
) -> Result<TargetOptions, &'static str> {
    let paths: Vec<_> = paths.into_iter().collect();
    match common_targets(&paths) {
        Ok(targets) => Ok(TargetOptions::Known(targets)),
        Err(UNSUPPORTED_FORMAT) if local && paths.len() == 1 && may_contain_audio(paths[0]) && Engine::discover().is_some() => {
            Ok(TargetOptions::InspectAudio)
        }
        Err(reason) => Err(reason),
    }
}

// An unknown extension may hide a recording, these are known not to.
fn may_contain_audio(path: &Path) -> bool {
    !is_archive_file_path(path)
        && !path.extension().and_then(OsStr::to_str).is_some_and(|extension| {
            ["exe", "dll", "sha256", "xlsx", "pptx"].iter().any(|kind| extension.eq_ignore_ascii_case(kind))
        })
}

pub(super) fn local_conversion_unavailable<'a>(
    paths: impl IntoIterator<Item = &'a Path>,
) -> Option<&'static str> {
    target_options(paths, true).err()
}

fn common_targets(paths: &[&Path]) -> Result<Vec<ConversionTarget>, &'static str> {
    if paths.iter().any(|path| path.extension().and_then(|extension| extension.to_str())
        .is_some_and(|extension| ["m3u", "m3u8", "pls"].iter().any(|kind| extension.eq_ignore_ascii_case(kind))))
    {
        return Err(PLAYLIST_SOURCE);
    }
    let images: Vec<_> = paths.iter().filter_map(|path| ImageFormat::detect(path)).collect();
    if !images.is_empty() {
        return if images.len() == paths.len() {
            available_targets(&ImageFormat::FORMATS, &images, ConversionTarget::Image)
        } else {
            Err(MIXED_TYPES)
        };
    }
    let audio_count = paths.iter().filter(|path| audio_conversion::supports_input(path)).count();
    if audio_count == 0 {
        let pandoc = markdown_export::Engine::discover().is_some();
        let office = office_filter::program().is_some();
        let word = office || legacy_word_preview::Engine::discover().is_some();
        return document_targets(paths.iter().copied(), pdf_export::available(), pandoc, word, office);
    }
    if audio_count != paths.len() {
        return Err(MIXED_TYPES);
    }
    if Engine::discover().is_none() {
        return Err(audio_conversion::ENGINE_REQUIRED);
    }
    let existing: Vec<_> = paths.iter().filter_map(|path| AudioFormat::detect(path)).collect();
    available_targets(&AudioFormat::FORMATS, &existing, ConversionTarget::Audio)
}

fn available_targets<T: Copy + PartialEq>(
    formats: &[T],
    sources: &[T],
    to_target: impl Fn(T) -> ConversionTarget,
) -> Result<Vec<ConversionTarget>, &'static str> {
    let targets: Vec<_> = formats.iter().copied().filter(|target| !sources.contains(target))
        .map(to_target).collect();
    if targets.is_empty() {
        Err("Zaznaczone pliki nie mają wspólnego formatu docelowego.")
    } else {
        Ok(targets)
    }
}

#[cfg(test)]
fn common_document_targets<'a>(
    paths: impl IntoIterator<Item = &'a Path>, pdf: bool, pandoc: bool,
) -> Result<Vec<ConversionTarget>, &'static str> {
    document_targets(paths, pdf, pandoc, false, false)
}

fn document_targets<'a>(
    paths: impl IntoIterator<Item = &'a Path>,
    include_pdf: bool,
    include_pandoc_exports: bool,
    word_reader: bool,
    word_writer: bool,
) -> Result<Vec<ConversionTarget>, &'static str> {
    let mut formats = paths.into_iter().map(|path| match Format::convertible(path) {
        Some(Format::LegacyWord) if !word_reader => Err("Odczyt DOC wymaga konwertera programu Word lub LibreOffice."),
        Some(Format::OpenDocument | Format::RichText) if !include_pandoc_exports =>
            Err("Konwersja ODT i RTF wymaga programu Pandoc."),
        Some(format) => Ok(format),
        None => Err(UNSUPPORTED_FORMAT),
    });
    let first = formats.next().ok_or("Wskaż plik do konwersji.")??;
    let mut can_export_doc = include_pandoc_exports && word_writer && first != Format::LegacyWord;
    let mut can_export_pdf = include_pdf && first != Format::Pdf;
    let mut can_export_word = include_pandoc_exports && first != Format::Word;
    let mut can_export_epub = include_pandoc_exports && first != Format::Epub;
    let mut targets = first.conversion_targets().to_vec();
    for format in formats {
        let format = format?;
        can_export_pdf &= format != Format::Pdf;
        can_export_word &= format != Format::Word;
        can_export_doc &= format != Format::LegacyWord;
        can_export_epub &= format != Format::Epub;
        let allowed = format.conversion_targets();
        targets.retain(|target| allowed.contains(target));
    }
    if can_export_pdf {
        targets.push(ConversionTarget::Pdf);
    }
    if can_export_word {
        targets.push(ConversionTarget::Word);
    }
    if can_export_doc {
        targets.push(ConversionTarget::LegacyWord);
    }
    if can_export_epub {
        targets.push(ConversionTarget::Epub);
    }
    if targets.is_empty() {
        Err("Zaznaczone pliki nie mają wspólnego formatu docelowego.")
    } else {
        Ok(targets)
    }
}

impl AppState {
    fn panel_conversion_sources(&self, panel_index: usize) -> Result<(Origin, Vec<SourceFile>), &'static str> {
        let panel = &self.panels[panel_index];
        let origin = Origin::for_location(&panel.location)?;
        if panel.only_hidden_marks() {
            return Err(panel_filter::HIDDEN_MARKS_MESSAGE);
        }
        let entries = if panel.marked.is_empty() {
            panel.selected_entry().into_iter().collect::<Vec<_>>()
        } else {
            panel.visible_entries().filter(|entry| entry.path.as_ref()
                .is_some_and(|path| panel.marked.contains(path))).collect()
        };
        let mut sources = Vec::with_capacity(entries.len());
        for entry in entries {
            let path = entry.path.as_ref().filter(|_| entry.kind == EntryKind::File).ok_or(SUPPORTED)?;
            sources.push(SourceFile { path: path.clone(), size: entry.size_bytes, preview_copy: None });
        }
        sources.sort_by(|left, right| left.path.cmp(&right.path));
        target_options(sources.iter().map(|source| source.path.as_path()), matches!(origin, Origin::Local))?;
        Ok((origin, sources))
    }

    pub(super) fn panel_conversion_unavailable(&self, panel_index: usize) -> Option<&'static str> {
        self.panel_conversion_sources(panel_index).err()
    }

    pub(super) unsafe fn convert_panel_documents(&mut self, panel_index: usize) {
        match self.panel_conversion_sources(panel_index) {
            Ok((origin, files)) => {
                let paths: Vec<_> = files.iter().map(|file| file.path.clone()).collect();
                if self.unlock_panel_items(panel_index, &paths) {
                    self.convert_sources(self.hwnd, panel_index, origin, files, true);
                }
            }
            Err(message) => self.notify(message),
        }
    }

    pub(super) fn can_convert_preview(location: &PanelLocation, path: &Path) -> bool {
        Origin::for_location(location).is_ok() && common_targets(&[path]).is_ok()
    }

    pub(super) unsafe fn convert_preview_file(
        &mut self, owner: HWND, panel_index: usize, location: &PanelLocation, path: PathBuf, size: Option<u64>,
        preview_copy: Option<Arc<WorkingFile>>, select_output: bool,
    ) {
        match Origin::for_location(location) {
            Ok(origin) => self.convert_sources(owner, panel_index, origin, vec![SourceFile { path, size, preview_copy }], select_output),
            Err(message) => self.notify(message),
        }
    }

    pub(super) unsafe fn convert_documents(
        &mut self,
        panel_index: usize,
        paths: Vec<PathBuf>,
        select_output: bool,
    ) {
        let files = paths.into_iter().map(|path| SourceFile { path, size: None, preview_copy: None }).collect();
        self.convert_sources(self.hwnd, panel_index, Origin::Local, files, select_output);
    }

    unsafe fn convert_sources(
        &mut self,
        owner: HWND,
        panel_index: usize,
        origin: Origin,
        files: Vec<SourceFile>,
        select_output: bool,
    ) {
        let local = matches!(origin, Origin::Local);
        let options = match target_options(files.iter().map(|source| source.path.as_path()), local) {
            Ok(options) => options,
            Err(reason) => {
                self.notify(reason);
                return;
            }
        };
        let inspect_audio = matches!(options, TargetOptions::InspectAudio);
        let mut targets = match options {
            TargetOptions::Known(targets) => targets,
            TargetOptions::InspectAudio => AudioFormat::FORMATS.into_iter().map(ConversionTarget::Audio).collect(),
        };
        let mut folders = Vec::new();
        if local {
            folders.push(OutputFolder::Sources);
        }
        if let Some(path) = self.panels[1 - panel_index].current_dir_owned() {
            folders.push(OutputFolder::Windows { name: "Folder drugiego panelu", path });
        } else if !local
            && let Ok(path) = panel_navigation::windows_folder(&windows::Win32::UI::Shell::FOLDERID_Downloads)
        {
            folders.push(OutputFolder::Windows { name: "Pobrane", path });
        }
        folders.push(OutputFolder::TypePath);
        let mut summary = if let [file] = files.as_slice() {
            format!("Źródło: {}", display_name(&file.path))
        } else {
            format!("Liczba plików: {}", files.len())
        };
        if !local {
            summary.push_str(&format!(". Zapisz w: {}", folders[0].label()));
        }
        if !targets.iter().any(|target| markdown_export::OUTPUTS.contains(target))
            && files.iter().all(|file| Format::convertible(&file.path).is_some())
            && markdown_export::Engine::discover().is_none()
        {
            summary.push_str(". ");
            summary.push_str(markdown_export::ENGINE_REQUIRED);
        }
        let audio = if matches!(targets.first(), Some(ConversionTarget::Audio(_))) {
            let Some(engine) = Engine::discover() else { return self.notify(audio_conversion::ENGINE_REQUIRED); };
            let inputs = local.then(|| files.iter().map(|source| source.path.clone()).collect::<Vec<_>>());
            let inspected = run_read_only_worker(owner, "Sprawdzanie nagrań", vec![summary.clone()], &self.nvda,
                move |canceled| -> io::Result<_> {
                    let supported = engine.targets(canceled)?;
                    let info = inputs.map(|paths| paths.iter().map(|path| engine.probe(path, canceled)).collect::<Vec<_>>());
                    Ok((engine, supported, info))
                });
            let (engine, supported, info) = match inspected {
                Ok(Some(Ok(value))) => value,
                Ok(None) => return,
                Ok(Some(Err(error))) | Err(error) => return self.report_error_for(owner, error),
            };
            if let Some(entries) = &info
                && entries.iter().all(Result::is_err)
                && let Some((file, Err(error))) = files.first().zip(entries.first())
            {
                if inspect_audio {
                    return self.notify(UNSUPPORTED_FORMAT);
                }
                return self.report_error_for(owner, format!("Nie można odczytać nagrania „{}”. {error}", display_name(&file.path)));
            }
            targets.retain(|target| matches!(target, ConversionTarget::Audio(format) if supported.contains(format)));
            if targets.is_empty() {
                return self.notify("Zainstalowany FFmpeg nie ma enkodera odpowiedniego dla wybranych nagrań.");
            }
            Some(PreparedAudio { engine, info })
        } else {
            None
        };
        let (title, progress_title) = match targets.first() {
            Some(ConversionTarget::Audio(_)) => ("Konwersja audio", "Konwertowanie audio"),
            Some(ConversionTarget::Image(_)) => ("Konwersja obrazów", "Konwertowanie obrazów"),
            _ => ("Konwersja dokumentów", "Konwertowanie dokumentów"),
        };
        let settings = match show_dialog(owner, &self.nvda, title, &summary, &targets, &folders, files.iter().all(|f|Format::convertible(&f.path)==Some(Format::Pdf))) {
            Ok(Some(settings)) => settings,
            Ok(None) => return,
            Err(error) => {
                self.report_error_for(owner, error);
                return;
            }
        };
        let written = Arc::new(Mutex::new(Vec::new()));
        let progress_results = written.clone();
        let destination = match &folders[settings.folder] {
            OutputFolder::Sources => None,
            OutputFolder::Windows { path, .. } => Some(path.clone()),
            OutputFolder::TypePath => {
                let Some(path) = self.type_transfer_folder(owner, panel_index) else { return; };
                Some(path)
            }
        };
        let dialog = run_progress_dialog(
            owner,
            progress_title,
            vec![summary],
            Some(&self.nvda),
            ProgressDialogOptions::file_transfer(),
            move |hwnd, sender, canceled, _| {
                let count = files.len();
                let mut report = Report::default();
                let mut pdf = None;
                let mut finished_seconds = 0.0;
                let total_seconds = audio.as_ref().and_then(PreparedAudio::total_seconds);
                for (index, source) in files.iter().enumerate() {
                    if canceled.load(Ordering::Acquire) {
                        report.stopped = true;
                        break;
                    }
                    let name = display_name(&source.path);
                    let mut last_percent = None;
                    let seconds_before = finished_seconds;
                    let mut progress = |elapsed: f64, duration: Option<f64>| {
                        let within = duration.map_or(0.0, |length| elapsed.clamp(0.0, length));
                        let fraction = total_seconds.map_or_else(
                            || (index as f64 + duration.map_or(0.0, |length| within / length)) / count as f64,
                            |total| (seconds_before + within) / total,
                        );
                        let percent = (fraction * 100.0).floor().min(99.0) as u8;
                        if last_percent.is_none_or(|last| percent > last) {
                            last_percent = Some(percent);
                            let _ = sender.send(ProgressEvent::Measured(
                                vec![format!("Plik {} z {count}", index + 1), name.clone(),
                                    format!("Postęp: {percent} procent")],
                                Some(percent),
                            ));
                            PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
                        }
                    };
                    progress(0.0, None);
                    let outcome = (|| {
                        let output = output_path(&source.path, destination.as_deref(), settings.target)?;
                        let prepared = origin.materialize(source, &canceled)?;
                        if let (Some(audio), ConversionTarget::Audio(to)) = (&audio, settings.target) {
                            let probed;
                            let info = if let Some(entries) = &audio.info {
                                entries[index].as_ref().map_err(|error| io::Error::other(error.to_string()))?
                            } else {
                                probed = audio.engine.probe(&prepared.path, &canceled)?;
                                &probed
                            };
                            let result = transfer_io::stage_converted_file(&output, settings.keep_both, &canceled, |staged| {
                                audio.engine.convert(&prepared.path, staged, to, info, &canceled, None,
                                    |elapsed| progress(elapsed, info.duration))
                            });
                            finished_seconds += info.duration.unwrap_or_default();
                            result.map(|path| (path, None))
                        } else if let ConversionTarget::Image(to) = settings.target {
                            transfer_io::stage_converted_file(&output, settings.keep_both, &canceled,
                                |staged| image_conversion::convert(&prepared.path, staged, to)).map(|path| (path, None))
                        } else {
                            convert_one(&prepared.path, &name, &output, settings, &canceled, &mut pdf, &mut progress)
                        }
                    })();
                    match outcome {
                        Ok((path, warning)) => {
                            report.saved(&path, warning);
                            progress_results.lock().unwrap_or_else(std::sync::PoisonError::into_inner).push(path);
                        }
                        Err(error) if canceled.load(Ordering::Acquire) && is_canceled_io_error(&error) => {
                            report.stopped = true;
                            break;
                        }
                        Err(error) => report.failed(&name, &error),
                    }
                }
                let (outcome, lines) = report.finish();
                let speech = lines[0].clone();
                let _ = sender.send(ProgressEvent::Finished { lines, speech, outcome });
                PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
            },
        );
        let outputs = written.lock().unwrap_or_else(std::sync::PoisonError::into_inner);
        // The cursor lands on the result only when the list itself has asked for it.
        let (mut shown, mut reloaded) = (false, false);
        for index in 0..self.panels.len() {
            let Some(folder) = self.panels[index].current_dir() else { continue; };
            if let Some(output) = outputs.iter().find(|output| output.parent() == Some(folder)) {
                let preferred = (select_output && index == panel_index).then(|| output.clone());
                reloaded |= owner == self.hwnd && index == self.active_panel;
                shown |= preferred.is_some() && owner == self.hwnd && !self.panels[index].filter.active();
                if let Err(error) = self.refresh_panel_after_mutation(index, preferred) {
                    self.report_error_for(owner, error);
                }
            }
        }
        match dialog {
            Ok(WorkerOutcome::Success) => {
                let message = if let [output] = outputs.as_slice() {
                    format!("Zapisano {}", display_name(output))
                } else {
                    format!("Liczba przekonwertowanych plików: {}", outputs.len())
                };
                if shown {
                    self.notify_extra_action(message);
                } else if reloaded {
                    self.notify_result(message);
                } else {
                    self.notify_non_interrupting(message);
                }
            }
            Err(error) => self.report_error_for(owner, error),
            _ => {}
        }
    }
}

#[derive(Default)]
struct Report {
    saved: usize,
    warned: usize,
    failed: usize,
    stopped: bool,
    details: Vec<String>,
}

impl Report {
    fn detail(&mut self, text: String) {
        if self.details.len() < 20 {
            self.details.push(text);
        }
    }

    fn saved(&mut self, path: &Path, warning: Option<String>) {
        self.saved += 1;
        if let Some(warning) = warning {
            self.warned += 1;
            self.detail(format!("Zapisano {}. Uwaga: {warning}", display_name(path)));
        }
    }

    fn failed(&mut self, name: &str, error: &io::Error) {
        self.failed += 1;
        self.detail(format!("{name}: {error}"));
    }

    // Anything short of a clean result keeps the window open with the details.
    fn finish(self) -> (WorkerOutcome, Vec<String>) {
        let Self { saved, warned, failed, stopped, mut details } = self;
        if !stopped && warned + failed == 0 {
            return (WorkerOutcome::Success, vec![String::new()]);
        }
        let mut summary = if stopped { "Anulowano konwersję. " } else { "" }.to_owned();
        summary.push_str(&format!("Liczba zapisanych plików: {saved}."));
        if failed != 0 {
            summary.push_str(&format!(" Liczba plików bez wyniku: {failed}."));
        }
        if warned != 0 {
            summary.push_str(&format!(" Liczba zapisanych plików z uwagami: {warned}."));
        }
        if stopped {
            details.insert(0, summary);
            return (WorkerOutcome::Canceled, details);
        }
        if saved + failed > 1 {
            details.insert(0, summary);
        }
        (WorkerOutcome::Error(details[0].clone()), details)
    }
}

struct PreparedAudio {
    engine: Engine,
    info: Option<Vec<io::Result<AudioInfo>>>,
}

impl PreparedAudio {
    fn total_seconds(&self) -> Option<f64> {
        self.info.as_ref()?.iter().map(|info| info.as_ref().ok()?.duration).sum()
    }
}

fn convert_one(
    source: &Path,
    title: &str,
    output: &Path,
    settings: Conversion,
    canceled: &AtomicBool,
    pdf: &mut Option<pdf_export::Renderer>,
    progress: &mut dyn FnMut(f64, Option<f64>),
) -> io::Result<(PathBuf, Option<String>)> {
    let format = Format::convertible(source).ok_or_else(|| io::Error::other(SUPPORTED))?;
    let pandoc = markdown_export::OUTPUTS.contains(&settings.target)
        .then(|| markdown_export::Engine::discover().ok_or_else(|| io::Error::other(markdown_export::ENGINE_REQUIRED)))
        .transpose()?;
    if format == Format::Markdown && let Some(engine) = &pandoc {
        let mut warning = None;
        let path = transfer_io::stage_converted_file(output, settings.keep_both, canceled, |staged| {
            warning = engine.export(source, staged, settings.target, canceled)?;
            Ok(())
        })?;
        return Ok((path, warning));
    }
    let file = fs::File::open(source)?;
    if !file.metadata()?.is_file() {
        return Err(io::Error::other("Źródło nie jest plikiem."));
    }
    let check_canceled = || if canceled.load(Ordering::Acquire) { Err(io::Error::from(io::ErrorKind::Interrupted)) } else { Ok(()) };
    let mut warning;
    let contents = match format {
        Format::Pdf => {
            drop(file);
            let reading = pdf_import::Reading { canceled, keep_pages: false, limit: None };
            let pages = pdf_import::extract(source, &reading, |done, total| progress(done as f64, Some(total as f64)))?;
            warning = pages.notice().map(|notice| format!("Tekst jest niepełny. {notice}"));
            match settings.target {
                ConversionTarget::PlainText if settings.clean_pdf=>pdf_import::clean_text(&pages),
                ConversionTarget::PlainText => pdf_import::into_text(&pages),
                ConversionTarget::Html | ConversionTarget::Word | ConversionTarget::LegacyWord | ConversionTarget::Epub => pdf_import::into_html(title, &pages),
                ConversionTarget::Markdown => pdf_import::into_markdown(title, &pages)?,
                _ => return Err(io::Error::other("Wybrany format docelowy jest niedostępny dla PDF.")),
            }
        }
        Format::Word | Format::Epub | Format::LegacyWord | Format::OpenDocument | Format::RichText => {
            let (html, remarks) = match format {
                Format::Word => document_preview::whole_docx(file, title, canceled)?,
                Format::Epub => document_preview::whole_epub(file, title, canceled)?,
                _ => {
                    let limit = document_preview::REMOTE_DOCX_LIMIT;
                    let bytes = read_prefix(file, limit)?;
                    if bytes.len() > limit {
                        return Err(io::Error::other("Konwersja DOC, ODT lub RTF obsługuje dokumenty do 16 MiB."));
                    }
                    let document = if let Some(reader) = format.pandoc_reader() {
                        markdown_export::Engine::discover()
                            .ok_or_else(|| io::Error::other("Odczyt dokumentu wymaga programu Pandoc."))?
                            .preview(&bytes, title, reader, canceled)
                    } else if office_filter::program().is_some() {
                        let docx = office_filter::convert(&bytes, false, canceled)?;
                        document_preview::from_docx(io::Cursor::new(docx), title, canceled)
                    } else {
                        legacy_word_preview::Engine::discover()
                            .ok_or_else(|| io::Error::other(legacy_word_preview::ENGINE_REQUIRED))?
                            .preview(&bytes, title, canceled)
                    }?;
                    if !document.complete {
                        return Err(io::Error::other("Dokument przekracza rozmiar obsługiwany przez konwersję."));
                    }
                    let html = match document.page {
                        Some(page) => fs::read_to_string(&page.file.path)?,
                        None => document.html,
                    };
                    (html, None)
                }
            };
            warning = remarks;
            check_canceled()?;
            match settings.target {
                ConversionTarget::Markdown => document_preview::html_to_markdown(&html)?,
                ConversionTarget::PlainText => document_preview::html_to_text(&html),
                _ => html,
            }
        }
        _ => {
            let bytes = read_prefix(file, document_preview::CONVERSION_LIMIT)?;
            if bytes.len() > document_preview::CONVERSION_LIMIT {
                return Err(io::Error::other(document_preview::CONVERSION_TOO_LONG));
            }
            let Decoded { text: source, warning: decoding } = decode(&bytes, format == Format::Html, false);
            warning = decoding;
            check_canceled()?;
            if settings.target == ConversionTarget::Pdf || pandoc.is_some() {
                document_preview::text_document(format, title, &source)?
            } else {
                document_preview::convert_text(format, settings.target, title, source)?
            }
        }
    };
    check_canceled()?;
    if let Some(engine) = pandoc {
        let contents = if format == Format::Pdf { contents } else {
            let (html, numbers) = document_preview::html_for_offline_conversion(&contents);
            warning = match (warning, numbers) {
                (Some(first), Some(second)) => Some(format!("{first} {second}")),
                (first, second) => first.or(second),
            };
            html
        };
        return transfer_io::stage_converted_file(output, settings.keep_both, canceled, |staged| {
            engine.export_html(&contents, title, staged, settings.target, canceled)
        }).map(|path| (path, warning));
    }
    let contents = if settings.target == ConversionTarget::Pdf {
        if pdf.is_none() {
            *pdf = Some(pdf_export::Renderer::new(canceled)?);
        }
        match pdf.as_ref().unwrap().render(&contents, canceled) {
            Ok(result) => result,
            Err(error) => {
                *pdf = None;
                return Err(error);
            }
        }
    } else if text_target(settings.target) {
        settings.text.encode(contents)?
    } else {
        contents.into_bytes()
    };
    transfer_io::write_converted_file(output, &contents, settings.keep_both, canceled).map(|path| (path, warning))
}

fn output_path(source: &Path, folder: Option<&Path>, target: ConversionTarget) -> io::Result<PathBuf> {
    let path = source.with_extension(target.extension());
    match folder {
        Some(folder) => {
            let name = path.file_name().and_then(OsStr::to_str).ok_or_else(|| io::Error::other("Brak nazwy wyniku."))?;
            transfer_io::local_child(folder, name)
        }
        None => Ok(path),
    }
}

#[derive(Clone, Copy)]
struct Conversion {
    text: TextOutput,
    clean_pdf: bool,
    target: ConversionTarget,
    folder: usize,
    keep_both: bool,
}

struct Dialog<'a> {
    summary: &'a str,
    targets: &'a [ConversionTarget],
    folders: &'a [OutputFolder],
    controls: Vec<HWND>,
    format: HWND,
    folder: HWND,
    options: [HWND; 4],
    pdf_only: bool,
    clean_pdf: HWND,
    dropdown_selection: Option<(HWND, LRESULT)>,
    keep_both: HWND,
    done: bool,
    result: Option<Conversion>,
}

pub(super) unsafe fn register() -> Result<(), String> {
    register_class(CLASS, Some(window_proc))
}

unsafe fn show_dialog(
    owner: HWND,
    nvda: &NvdaController,
    title: &str,
    summary: &str,
    targets: &[ConversionTarget],
    folders: &[OutputFolder],
    pdf_only:bool,
) -> Result<Option<Conversion>, String> {
    let previous_focus = GetFocus();
    let mut dialog = Dialog {
        summary, targets, folders, controls: Vec::new(),
        pdf_only,clean_pdf:null_mut(),options:[null_mut();4], format: null_mut(), folder: null_mut(), dropdown_selection: None, keep_both: null_mut(),
        done: false, result: None,
    };
    EnableWindow(owner, 0);
    let hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME | WS_EX_CONTROLPARENT, wide(CLASS).as_ptr(),
        wide(title).as_ptr(), WS_CAPTION | WS_SYSMENU | WS_CLIPCHILDREN,
        CW_USEDEFAULT, CW_USEDEFAULT, 624, if targets.iter().copied().any(text_target){if pdf_only{362}else{330}}else{254}, owner, null_mut(), GetModuleHandleW(null()),
        (&mut dialog as *mut Dialog<'_>).cast(),
    );
    if hwnd.is_null() {
        EnableWindow(owner, 1);
        SetFocus(previous_focus);
        return Err(last_error_message("Nie udało się otworzyć konwersji"));
    }
    let _apartment = ComApartment::new();
    let accessibility: Option<IAccPropServices> =
        CoCreateInstance(&CLSID_AccPropServices, None, CLSCTX_INPROC_SERVER).ok();
    let names = [(dialog.format, FORMAT_LABEL), (dialog.folder, FOLDER_LABEL), (dialog.options[1],"Kodowanie wyniku"), (dialog.options[3],"Końce wierszy")];
    let properties = [PROPID_ACC_NAME, Name_Property_GUID];
    if let Some(services) = &accessibility {
        for (control, name) in names.into_iter().filter(|(control, _)| !control.is_null()) {
            let name = wide(name);
            for property in properties {
                let _ = services.SetHwndPropStr(windows::Win32::Foundation::HWND(control),
                    OBJID_CLIENT as u32, CHILDID_SELF, property, PCWSTR(name.as_ptr()));
            }
        }
    }
    ShowWindow(hwnd, SW_SHOW);
    SetFocus(dialog.format);
    nvda.speak_non_interrupting(&format!("{title}. {summary}"));
    let mut message: MSG = std::mem::zeroed();
    while !dialog.done {
        match GetMessageW(&mut message, null_mut(), 0, 0) {
            -1 => break,
            0 => { PostQuitMessage(message.wParam as i32); break; }
            _ => {}
        }
        let focused = GetFocus();
        let for_dialog = message.hwnd == hwnd || IsChild(hwnd, message.hwnd) != 0;
        let drop_open = (focused == dialog.format || focused == dialog.folder || dialog.options.contains(&focused))
            && !focused.is_null() && SendMessageW(focused, CB_GETDROPPEDSTATE, 0, 0) != 0;
        if message.message == WM_KEYDOWN && (drop_open || for_dialog) {
            if is_repeated_dialog_action(&message) {
                continue;
            }
            let key = message.wParam as u16;
            if drop_open && matches!(key, VK_RETURN | VK_ESCAPE) {
                // Closing the native drop-down can change its selection. Keep the
                // highlighted item on Enter, or the pre-drop-down item on Escape.
                let before = dialog.dropdown_selection.take();
                let current = SendMessageW(focused, CB_GETCURSEL, 0, 0);
                let selection = match before {
                    Some((control, index)) if key == VK_ESCAPE && control == focused => index,
                    _ => current,
                };
                SendMessageW(focused, CB_SHOWDROPDOWN, 0, 0);
                if SendMessageW(focused, CB_GETCURSEL, 0, 0) != selection {
                    SendMessageW(focused, CB_SETCURSEL, selection as WPARAM, 0);
                    NotifyWinEvent(
                        EVENT_OBJECT_VALUECHANGE, windows::Win32::Foundation::HWND(focused),
                        OBJID_CLIENT, CHILDID_SELF as i32,
                    );
                }
                update_text_controls(&dialog);
                continue;
            }
        }
        if !drop_open && for_dialog {
            if message.message == WM_KEYDOWN {
                match message.wParam as u16 {
                    VK_TAB => {
                        let visible=dialog.controls.iter().copied().filter(|&c|windows_sys::Win32::UI::WindowsAndMessaging::IsWindowVisible(c)!=0).collect::<Vec<_>>();
                        focus_in_order(&visible, focused, shift_pressed()); continue;
                    }
                    VK_ESCAPE => break,
                    VK_RETURN => {
                        let last = dialog.controls.last().copied();
                        let command = if Some(focused) == last { ID_DIALOG_CANCEL } else { ID_DIALOG_OK };
                        SendMessageW(hwnd, WM_COMMAND, command as WPARAM, 0);
                        continue;
                    }
                    _ => {}
                }
            }
            if message.message == windows_sys::Win32::UI::WindowsAndMessaging::WM_SYSKEYDOWN
                && !ctrl_pressed() && GetKeyState(i32::from(VK_LMENU)) < 0
            {
                match message.wParam as u8 {
                    b'F' => { SetFocus(dialog.format); continue; }
                    b'Z' if !dialog.folder.is_null() => { SetFocus(dialog.folder); continue; }
                    _ => {}
                }
            }
        }
        TranslateMessage(&message);
        DispatchMessageW(&message);
    }
    if let Some(services) = &accessibility {
        for (control, _) in names.into_iter().filter(|(control, _)| !control.is_null()) {
            let _ = services.ClearHwndProps(windows::Win32::Foundation::HWND(control),
                OBJID_CLIENT as u32, CHILDID_SELF, &properties);
        }
    }
    EnableWindow(owner, 1);
    DestroyWindow(hwnd);
    SetFocus(if IsWindow(previous_focus) != 0 { previous_focus } else { owner });
    Ok(dialog.result)
}

unsafe extern "system" fn window_proc(hwnd: HWND, message: u32, wparam: WPARAM, lparam: LPARAM) -> LRESULT {
    if message == WM_NCCREATE {
        let create = lparam as *const CREATESTRUCTW;
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, (*create).lpCreateParams as isize);
        return DefWindowProcW(hwnd, message, wparam, lparam);
    }
    let dialog = GetWindowLongPtrW(hwnd, GWLP_USERDATA) as *mut Dialog<'_>;
    if let Some(dialog) = dialog.as_mut() {
        match message {
            WM_CREATE => return if create_controls(hwnd, dialog) { 0 } else { -1 },
            WM_CLOSE => { dialog.done = true; return 0; }
            WM_COMMAND => match i32::from(loword(wparam as u32)) {
                FORMAT_ID if hiword(wparam as u32)==CBN_SELCHANGE as u16=>{
                    update_text_controls(dialog);return 0;
                }
                FORMAT_ID | FOLDER_ID | ENCODING_ID | ENDING_ID if hiword(wparam as u32) == CBN_DROPDOWN as u16 => {
                    let combo = lparam as HWND;
                    dialog.dropdown_selection = Some((combo, SendMessageW(combo, CB_GETCURSEL, 0, 0)));
                    return 0;
                }
                ID_DIALOG_OK => {
                    let selected = SendMessageW(dialog.format, CB_GETCURSEL, 0, 0) as usize;
                    let folder = if dialog.folder.is_null() {
                        0
                    } else {
                        SendMessageW(dialog.folder, CB_GETCURSEL, 0, 0) as usize
                    };
                    if let Some(&target) = dialog.targets.get(selected)
                        && folder < dialog.folders.len()
                    {
                        dialog.result = Some(Conversion {
                            clean_pdf:dialog.pdf_only && target==ConversionTarget::PlainText && SendMessageW(dialog.clean_pdf,BM_GETCHECK,0,0)!=0,
                            text:if text_target(target){TextOutput{
                                encoding:SendMessageW(dialog.options[1],CB_GETCURSEL,0,0) as usize,
                                ending:SendMessageW(dialog.options[3],CB_GETCURSEL,0,0) as usize,
                            }}else{TextOutput::default()},
                            target,
                            folder,
                            keep_both: SendMessageW(dialog.keep_both, BM_GETCHECK, 0, 0) != 0,
                        });
                        dialog.done = true;
                    }
                    return 0;
                }
                ID_DIALOG_CANCEL => { dialog.done = true; return 0; }
                _ => {}
            }
            _ => {}
        }
    }
    DefWindowProcW(hwnd, message, wparam, lparam)
}

unsafe fn update_text_controls(dialog: &Dialog<'_>) {
    let idx = SendMessageW(dialog.format, CB_GETCURSEL, 0, 0) as usize;
    let visible = dialog.targets.get(idx).is_some_and(|&t| text_target(t));
    if !dialog.clean_pdf.is_null() {
        ShowWindow(
            dialog.clean_pdf,
            if dialog.targets.get(idx) == Some(&ConversionTarget::PlainText) {
                SW_SHOW
            } else {
                windows_sys::Win32::UI::WindowsAndMessaging::SW_HIDE
            },
        );
    }
    for h in dialog.options {
        if !h.is_null() {
            ShowWindow(
                h,
                if visible {
                    SW_SHOW
                } else {
                    windows_sys::Win32::UI::WindowsAndMessaging::SW_HIDE
                },
            );
        }
    }
}

unsafe fn create_controls(hwnd: HWND, dialog: &mut Dialog<'_>) -> bool {
    let font = GetStockObject(DEFAULT_GUI_FONT as i32) as WPARAM;
    let control = |class: &str, title: &str, id: i32, style: u32, [x, y, w, h]: [i32; 4]| {
        let handle = CreateWindowExW(0, wide(class).as_ptr(), wide(title).as_ptr(),
            WS_CHILD | WS_VISIBLE | style, x, y, w, h, hwnd, id as HMENU,
            GetModuleHandleW(null()), null_mut());
        if !handle.is_null() {
            SendMessageW(handle, WM_SETFONT, font, 1);
        }
        handle
    };
    let source = control("LISTBOX", "", ID_DIALOG_INFO, WS_TABSTOP | WS_BORDER | WS_HSCROLL, [12, 12, 576, 26]);
    populate_listbox_lines(source, &[dialog.summary.to_owned()]);
    control("STATIC", "&Format docelowy:", 0, 0, [12, 54, 144, 24]);
    let style = WS_TABSTOP | WS_VSCROLL | CBS_DROPDOWNLIST as u32;
    dialog.format = control("COMBOBOX", "", FORMAT_ID, style, [164, 50, 424, 132]);
    for target in dialog.targets {
        SendMessageW(dialog.format, CB_ADDSTRING, 0, wide(target.label()).as_ptr() as LPARAM);
    }
    SendMessageW(dialog.format, CB_SETCURSEL, 0, 0);
    dialog.controls.extend([source, dialog.format]);
    if dialog.folders.len() > 1 {
        control("STATIC", "&Zapisz w:", 0, 0, [12, 92, 144, 24]);
        dialog.folder = control("COMBOBOX", "", FOLDER_ID, style, [164, 88, 424, 132]);
        for folder in dialog.folders {
            let label = folder.label();
            SendMessageW(dialog.folder, CB_ADDSTRING, 0, wide(&label).as_ptr() as LPARAM);
        }
        SendMessageW(dialog.folder, CB_SETCURSEL, 0, 0);
        dialog.controls.push(dialog.folder);
    } else {
        let label = format!("Zapisz w: {}", dialog.folders[0].label());
        control("STATIC", &label, 0, 0, [12, 92, 576, 24]);
    }
    let dy=if dialog.targets.iter().copied().any(text_target){
        for (i,(id,name,items)) in [(ENCODING_ID,"Kodowanie wyniku",TextOutput::labels()),(ENDING_ID,"Końce wierszy",TextOutput::endings())].into_iter().enumerate(){
            let y=124+38*i as i32;
            dialog.options[2*i]=control("STATIC",name,0,0,[12,y+4,148,24]);
            let combo=control("COMBOBOX","",id,style,[164,y,424,228]);
            for item in items{
                if SendMessageW(combo,CB_ADDSTRING,0,wide(item).as_ptr() as LPARAM)<0{return false;}
            }
            SendMessageW(combo,CB_SETCURSEL,0,0);
            dialog.options[2*i+1]=combo;
            dialog.controls.push(combo);
        }
        if dialog.pdf_only{
            dialog.clean_pdf=control("BUTTON","Pomiń stałe nagłówki i stopki, scal podzielone słowa w TXT",3715,
                WS_TABSTOP | BS_AUTOCHECKBOX as u32,[12,199,576,24]);
            dialog.controls.push(dialog.clean_pdf);
        }
        update_text_controls(dialog);
        if dialog.pdf_only{108}else{76}
    }else{0};
    dialog.keep_both = control("BUTTON", "Zachowuj obie wersje przy zajętej nazwie", KEEP_BOTH_ID,
        WS_TABSTOP | BS_AUTOCHECKBOX as u32, [12, 125+dy, 576, 24]);
    let start = control("BUTTON", "Konwertuj", ID_DIALOG_OK,
        WS_TABSTOP | BS_DEFPUSHBUTTON as u32, [344, 172+dy, 115, 28]);
    let cancel = control("BUTTON", "Anuluj", ID_DIALOG_CANCEL,
        WS_TABSTOP | BS_PUSHBUTTON as u32, [472, 172+dy, 116, 28]);
    dialog.controls.extend([dialog.keep_both, start, cancel]);
    dialog.controls.iter().all(|control| !control.is_null())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn old_polish_encodings_are_converted_with_letters_and_a_warning() {
        let folder = tempfile::tempdir().unwrap();
        let convert = |name: &str, bytes: &[u8], target| {
            let source = folder.path().join(name);
            fs::write(&source, bytes).unwrap();
            let output = output_path(&source, None, target).unwrap();
            let settings = Conversion { clean_pdf: false, text: TextOutput::default(), target, folder: 0, keep_both: true };
            let (path, warning) = convert_one(&source, name, &output, settings, &AtomicBool::new(false), &mut None, &mut |_, _| {}).unwrap();
            (fs::read_to_string(path).unwrap(), warning)
        };
        let (text, warning) = convert("stary.txt", b"\x8cwi\xeato \xb9", ConversionTarget::Html);
        assert!(text.contains("Święto ą") && !text.contains("Uwaga"));
        assert!(warning.unwrap().contains("windows-1250"));
        let (text, warning) = convert("strona.html", b"<meta charset=iso-8859-2><p>\xb6nieg", ConversionTarget::PlainText);
        assert_eq!((text.as_str(), warning), ("śnieg", None));
        assert_eq!(convert("nowy.md", "śnieg".as_bytes(), ConversionTarget::PlainText).1, None);
        // The preview limit does not apply here.
        let long = "wiersz tekstu\n".repeat(100_000);
        let (text, warning) = convert("długi.txt", long.as_bytes(), ConversionTarget::Html);
        assert!(text.len() > long.len() && warning.is_none());
    }

    #[test]
    fn reports_name_the_reason_and_never_hide_warnings() {
        let report = |saved: usize, warnings: usize, failed: usize, stopped| {
            let mut report = Report { stopped, ..Report::default() };
            for index in 0..saved {
                report.saved(Path::new("C:/a/wynik.md"), (index < warnings).then(|| "Litery.".to_owned()));
            }
            for _ in 0..failed {
                report.failed("umowa.docx", &io::Error::other("Plik docelowy już istnieje."));
            }
            report.finish()
        };
        assert!(report(2, 0, 0, false).0 == WorkerOutcome::Success);
        let (outcome, lines) = report(1, 1, 0, false);
        assert_eq!(lines, ["Zapisano wynik.md. Uwaga: Litery."]);
        assert!(outcome == WorkerOutcome::Error(lines[0].clone()));
        assert_eq!(report(0, 0, 1, false).1, ["umowa.docx: Plik docelowy już istnieje."]);
        let lines = report(2, 1, 1, false).1;
        assert_eq!(lines[0], "Liczba zapisanych plików: 2. Liczba plików bez wyniku: 1. Liczba zapisanych plików z uwagami: 1.");
        assert_eq!(lines.len(), 3);
        let (outcome, lines) = report(1, 0, 0, true);
        assert!(outcome == WorkerOutcome::Canceled);
        assert_eq!(lines, ["Anulowano konwersję. Liczba zapisanych plików: 1."]);
    }

    #[test]
    fn office_targets_match_available_readers_and_writers() {
        use ConversionTarget::{Epub,Html,Markdown,PlainText,LegacyWord,Word,Pdf};
        let doc = [Path::new("x.DOC")];
        let mix = [Path::new("a.odt"),Path::new("b.RTF")];
        assert!(document_targets(doc,true,true,false,false).is_err());
        assert!(document_targets(mix,true,false,true,true).is_err());
        assert_eq!(document_targets(doc,true,false,true,false), Ok(vec![Html,Markdown,PlainText,Pdf]));
        assert_eq!(document_targets(doc,true,true,true,true), Ok(vec![Html,Markdown,PlainText,Pdf,Word,Epub]));
        assert_eq!(document_targets(mix,true,true,true,true), Ok(vec![Html,Markdown,PlainText,Pdf,Word,LegacyWord,Epub]));
        assert_eq!(document_targets([Path::new("x.epub"),Path::new("y.docx")],false,true,true,true), Ok(vec![Html,Markdown,PlainText,LegacyWord]));
        assert_eq!(LegacyWord.extension(), "doc");
        assert_eq!(LegacyWord.label(),"Word 97–2003 (DOC)");
    }

    #[test]
    fn offers_only_the_shared_targets_for_all_selected_documents() {
        use ConversionTarget::{Html, Markdown, Pdf, PlainText};
        assert_eq!(common_document_targets([Path::new("one.md"), Path::new("two.md")], false, false), Ok(vec![Html, PlainText]));
        assert_eq!(common_document_targets([Path::new("one.txt"), Path::new("two.md")], false, false), Ok(vec![Html]));
        assert_eq!(common_document_targets([Path::new("one.htm"), Path::new("two.md")], false, false), Ok(vec![PlainText]));
        assert_eq!(common_document_targets([Path::new("one.htm"), Path::new("two.html")], true, false), Ok(vec![PlainText, Markdown, Pdf]));
        assert_eq!(common_document_targets([Path::new("one.txt"), Path::new("two.htm")], true, false), Ok(vec![Markdown, Pdf]));
        assert_eq!(common_document_targets([Path::new("one.txt"), Path::new("two.htm")], false, false), Ok(vec![Markdown]));
        assert_eq!(common_document_targets([Path::new("one.txt"), Path::new("two.pdf")], true, false), Ok(vec![Html, Markdown]));
        assert_eq!(common_document_targets([Path::new("one.pdf")], true, false), Ok(vec![PlainText, Html, Markdown]));
        assert_eq!(common_document_targets([
            Path::new("one.txt"), Path::new("two.html"), Path::new("three.docx"), Path::new("four.epub"), Path::new("five.pdf"),
        ], true, false), Ok(vec![Markdown]));
    }

    #[test]
    fn word_and_epub_require_the_engine_and_supported_inputs() {
        use ConversionTarget::{Epub, Html, Markdown, Pdf, PlainText, Word};
        let markdown = [Path::new("one.markdown"), Path::new("two.MD")];
        assert_eq!(common_document_targets(markdown, true, true), Ok(vec![Html, PlainText, Pdf, Word, Epub]));
        assert_eq!(common_document_targets(markdown, true, false), Ok(vec![Html, PlainText, Pdf]));
        assert_eq!(common_document_targets([Path::new("one.pdf")], true, true), Ok(vec![PlainText, Html, Markdown, Word, Epub]));
        assert_eq!(common_document_targets([markdown[0], Path::new("two.pdf")], true, true), Ok(vec![Html, PlainText, Word, Epub]));
        assert_eq!(common_document_targets([markdown[0], Path::new("two.pdf")], true, false), Ok(vec![Html, PlainText]));
        assert_eq!(common_document_targets([markdown[0], Path::new("two.docx")], true, true), Ok(vec![Html, PlainText, Pdf, Epub]));
        assert_eq!(common_document_targets([Path::new("one.html")], true, true), Ok(vec![PlainText, Markdown, Pdf, Word, Epub]));
        assert_eq!(common_document_targets([Path::new("one.txt")], true, true), Ok(vec![Html, Markdown, Pdf, Word, Epub]));
        assert_eq!(common_document_targets([Path::new("one.epub")], true, true), Ok(vec![Html, Markdown, PlainText, Pdf, Word]));
        assert_eq!(common_document_targets([Path::new("one.epub"), Path::new("two.docx")], true, true), Ok(vec![Html, Markdown, PlainText, Pdf]));
    }

    #[test]
    fn audio_targets_exclude_the_source_types_and_preserve_the_ui_labels() {
        assert_eq!(AudioFormat::detect(Path::new("Nagranie.MP3")), Some(AudioFormat::Mp3));
        assert_eq!(AudioFormat::detect(Path::new("Nagranie.html")), None);
        assert_eq!(available_targets(&AudioFormat::FORMATS, &[AudioFormat::Mp3, AudioFormat::Wav], ConversionTarget::Audio),
            Ok(vec![ConversionTarget::Audio(AudioFormat::Ogg), ConversionTarget::Audio(AudioFormat::Flac)]));
        assert_eq!(ConversionTarget::Audio(AudioFormat::Ogg).label(), "Ogg Vorbis");
        assert!(available_targets(&AudioFormat::FORMATS, &AudioFormat::FORMATS, ConversionTarget::Audio).is_err());
    }

    #[test]
    fn extra_audio_inputs_keep_the_four_output_choices() {
        let names = [
            "n.M4A", "n.m4b", "n.aac", "n.OPUS", "n.oga", "n.aiff", "n.aif", "n.wma",
            "n.mp1", "n.MP2", "n.mpa", "n.mpe", "n.mpga", "n.MPEG", "n.mpg", "n.mka", "n.webm", "n.mp4", "n.mov", "n.m2ts",
            "n.MKV", "n.ts", "n.aifc",
            "n.ALAC", "n.caf", "n.ape", "n.wv", "n.AC3", "n.eac3", "n.amr", "n.au", "n.dsf",
        ];
        for name in names {
            assert!(audio_conversion::supports_input(Path::new(name)), "{name}");
            assert!(AudioFormat::detect(Path::new(name)).is_none(), "{name}");
            let targets = common_targets(&[Path::new(name)]);
            if Engine::discover().is_some() {
                assert_eq!(targets, Ok(AudioFormat::FORMATS.into_iter().map(ConversionTarget::Audio).collect()));
            } else {
                assert_eq!(targets, Err(audio_conversion::ENGINE_REQUIRED));
            }
        }
        assert_eq!(common_targets(&[Path::new("nieobsługiwany.bin")]), Err(UNSUPPORTED_FORMAT));
        assert_eq!(common_targets(&[Path::new("tekst.html"), Path::new("nagranie.aac")]), Err(MIXED_TYPES));
    }

    #[test]
    fn an_unknown_recording_name_can_be_inspected_only_as_a_single_local_source() {
        for path in [Path::new("Nagranie"), Path::new("Nagranie.bin")] {
            if Engine::discover().is_some() {
                assert!(matches!(target_options([path], true), Ok(TargetOptions::InspectAudio)));
            } else {
                assert!(matches!(target_options([path], true), Err(UNSUPPORTED_FORMAT)));
            }
            assert!(matches!(target_options([path], false), Err(UNSUPPORTED_FORMAT)));
            assert!(matches!(target_options([path, Path::new("Tekst.md")], true), Err(UNSUPPORTED_FORMAT)));
        }
        for name in ["Paczka.zip", "Obraz.iso", "Program.EXE", "Tabela.xlsx", "Paczka.zip.sha256"] {
            assert!(matches!(target_options([Path::new(name)], true), Err(UNSUPPORTED_FORMAT)), "{name}");
        }
        assert!(matches!(target_options([Path::new("Stacje.m3u8")], true), Err(PLAYLIST_SOURCE)));
        assert!(matches!(target_options([Path::new("Dokument.html")], true), Ok(TargetOptions::Known(_))));
    }

    #[test]
    fn playlists_require_a_recording_instead_of_showing_document_targets() {
        for name in ["Stacje.M3U8", "Stacje.m3u", "Stacje.PLS"] {
            let playlist = Path::new(name);
            assert_eq!(common_targets(&[playlist]), Err(PLAYLIST_SOURCE));
            assert_eq!(common_targets(&[Path::new("Nagranie.wav"), playlist]), Err(PLAYLIST_SOURCE));
        }
    }

    #[test]
    fn image_targets_handle_mixed_extensions_and_exclude_the_source_formats() {
        use ImageFormat::{Jpeg, Png, WebP};
        assert_eq!(ImageFormat::detect(Path::new("Zdjęcie.JPEG")), Some(Jpeg));
        assert_eq!(common_targets(&[Path::new("one.JPG"), Path::new("two.bmp")]),
            Ok(vec![ConversionTarget::Image(Png), ConversionTarget::Image(WebP)]));
        assert_eq!(common_targets(&[Path::new("one.png"), Path::new("two.docx")]), Err(MIXED_TYPES));
    }

    #[test]
    #[ignore = "Wymaga lokalnego Pandoca"]
    fn pandoc_round_trip_preserves_polish_text_in_epub_and_docx() {
        use ConversionTarget::{Epub, PlainText, Word};
        let root = unique_temp_file_path("AmigaFmTests", "pandoc-documents").unwrap();
        fs::create_dir_all(&root).unwrap();
        let text = "Zażółć gęślą jaźń";
        fs::write(root.join("test.html"), format!("<p>{text}</p>")).unwrap();
        let canceled = AtomicBool::new(false);
        for (input, output, target) in [
            ("test.html", "test.epub", Epub),
            ("test.epub", "test.docx", Word),
            ("test.docx", "word.txt", PlainText),
            ("test.epub", "epub.txt", PlainText),
        ] {
            let settings = Conversion { clean_pdf:false,text:TextOutput::default(), target, folder: 0, keep_both: false };
            let (result, _) = convert_one(&root.join(input), input, &root.join(output), settings, &canceled, &mut None, &mut |_, _| {}).unwrap();
            if target == PlainText {
                assert!(fs::read_to_string(result).unwrap().contains(text));
            }
        }
        for file in ["test.html", "test.epub", "test.docx", "word.txt", "epub.txt"] {
            fs::remove_file(root.join(file)).unwrap();
        }
        fs::remove_dir(root).unwrap();
    }

    #[test]
    fn conversion_keeps_sources_existing_outputs_and_numbered_results() {
        let root = unique_temp_file_path("AmigaFmTests", "convert-documents").unwrap();
        let left = root.join("Źródło");
        let right = root.join("Drugi panel");
        fs::create_dir_all(&left).unwrap();
        fs::create_dir_all(&right).unwrap();
        let source = left.join("Notatka.md");
        let target = right.join("Notatka.html");
        let previous = b"existing output";
        fs::write(&source, "# Oryginał").unwrap();
        fs::write(&target, previous).unwrap();
        let mut settings = Conversion { clean_pdf:false,text:TextOutput::default(), target: ConversionTarget::Html, folder: 1, keep_both: false };
        let canceled = AtomicBool::new(false);
        assert!(convert_one(&source, "Notatka.md", &target, settings, &canceled, &mut None, &mut |_, _| {}).is_err());
        settings.keep_both = true;
        let (result, _) = convert_one(&source, "Notatka.md", &target, settings, &canceled, &mut None, &mut |_, _| {}).unwrap();
        assert_eq!(result, right.join("Notatka (2).html"));
        assert!(fs::read_to_string(&result).unwrap().contains("<h1>Oryginał</h1>"));
        assert_eq!(fs::read(&target).unwrap(), previous);
        assert_eq!(fs::read_to_string(&source).unwrap(), "# Oryginał");
        canceled.store(true, Ordering::Release);
        let error = convert_one(&source, "Notatka.md", &target, settings, &canceled, &mut None, &mut |_, _| {}).unwrap_err();
        assert_eq!(error.kind(), io::ErrorKind::Interrupted);
        assert_eq!(fs::read_dir(&right).unwrap().count(), 2);
        fs::remove_file(source).unwrap();
        fs::remove_file(target).unwrap();
        fs::remove_file(result).unwrap();
        fs::remove_dir(left).unwrap();
        fs::remove_dir(right).unwrap();
        fs::remove_dir(root).unwrap();
    }

    #[test]
    fn external_conversion_uses_the_original_name_and_keeps_the_preview_copy_alive() {
        let output = Path::new(r"C:\Wyniki");
        let name = Path::new(r"Dźwięki\Próba Łodzi.txt");
        assert_eq!(output_path(name, Some(output), ConversionTarget::Markdown).unwrap(),
            output.join("Próba Łodzi.md"));
        assert!(output_path(Path::new(r"Dźwięki\strumień:plik.txt"), Some(output), ConversionTarget::Markdown).is_err());
        let temporary = unique_temp_file_path("AmigaFmTests", "przygotowany.pdf").unwrap();
        fs::write(&temporary, b"exact preview").unwrap();
        let entry = SourceFile {
            path: PathBuf::from("Inna nazwa.pdf"),
            size: Some(13),
            preview_copy: Some(Arc::new(WorkingFile { path: temporary.clone(), temporary: true })),
        };
        let canceled = Arc::new(AtomicBool::new(false));
        let file = Origin::Archive(PathBuf::from("Archiwum.zip")).materialize(&entry, &canceled).unwrap();
        assert_eq!(file.path, temporary);
        assert_eq!(fs::read(&file.path).unwrap(), b"exact preview");
        drop(file);
        assert!(temporary.exists());
        drop(entry);
        assert!(!temporary.exists());
    }
}

#[test]
fn text_output_options_round_trip() {
    let s = "Zażółć gęślą jaźń\r\nŁódź";
    for encoding in 0..TextOutput::labels().len() {
        for ending in 0..TextOutput::endings().len() {
            let bytes = TextOutput { encoding, ending }.encode(s.into()).unwrap();
            let style = if ending == 0 {
                Eol::Windows
            } else {
                Eol::ALL[ending - 1]
            };
            assert_eq!(decode(&bytes, false, false).text, s.replace("\r\n", style.text()));
        }
        if encoding >= 4 {
            assert!(TextOutput { encoding, ending: 0 }.encode("😀".into()).is_err());
        }
    }
    for t in [ConversionTarget::Markdown, ConversionTarget::PlainText] {
        assert!(text_target(t));
    }
    for t in [
        ConversionTarget::Html,
        ConversionTarget::Pdf,
        ConversionTarget::Word,
        ConversionTarget::Epub,
    ] {
        assert!(!text_target(t));
    }
}

// Exercise the real child controls without ever showing or activating the parent.
#[test]
fn text_output_hidden_controls_follow_format_and_reopen() {
    use windows_sys::Win32::UI::WindowsAndMessaging::{
        CB_GETCOUNT, CB_GETLBTEXT, CB_GETLBTEXTLEN, GWL_STYLE, GetWindowLongW,
    };
    unsafe {
        register().unwrap();
        for accept in [false, true] {
            let targets = [
                ConversionTarget::Html,
                ConversionTarget::Markdown,
                ConversionTarget::PlainText,
            ];
            let mut dialog = Dialog {
                summary: "Dokument próbny",
                targets: &targets,
                folders: &[OutputFolder::Sources],
                controls: Vec::new(),
                format: null_mut(),
                folder: null_mut(),
                options: [null_mut(); 4],
                pdf_only: true,
                clean_pdf: null_mut(),
                dropdown_selection: None,
                keep_both: null_mut(),
                done: false,
                result: None,
            };
            let hwnd = CreateWindowExW(
                0,
                wide(CLASS).as_ptr(),
                wide("Test").as_ptr(),
                WS_CAPTION,
                0,
                0,
                624,
                362,
                null_mut(),
                null_mut(),
                GetModuleHandleW(null()),
                (&mut dialog as *mut Dialog<'_>).cast(),
            );
            assert!(!hwnd.is_null());
            let visible = |h| GetWindowLongW(h, GWL_STYLE) as u32 & WS_VISIBLE != 0;
            assert!(!visible(hwnd));
            for i in [0, 1, 2, 0, 2] {
                SendMessageW(dialog.format, CB_SETCURSEL, i, 0);
                SendMessageW(
                    hwnd,
                    WM_COMMAND,
                    FORMAT_ID as usize | ((CBN_SELCHANGE as usize) << 16),
                    dialog.format as LPARAM,
                );
                assert!(dialog.options.iter().all(|&h| visible(h) == (i != 0)));
                assert_eq!(visible(dialog.clean_pdf), i == 2);
            }
            for (control, labels) in [
                (dialog.options[1], TextOutput::labels()),
                (dialog.options[3], TextOutput::endings()),
            ] {
                assert_eq!(SendMessageW(control, CB_GETCURSEL, 0, 0), 0);
                assert_eq!(SendMessageW(control, CB_GETCOUNT, 0, 0) as usize, labels.len());
                for (idx, expected) in labels.iter().enumerate() {
                    let size = SendMessageW(control, CB_GETLBTEXTLEN, idx, 0);
                    assert!(size > 0 && size < 256);
                    let mut buf = vec![0u16; size as usize + 1];
                    SendMessageW(control, CB_GETLBTEXT, idx, buf.as_mut_ptr() as LPARAM);
                    assert_eq!(&String::from_utf16(&buf[..size as usize]).unwrap(), expected);
                }
            }
            SendMessageW(dialog.options[1], CB_SETCURSEL, 7, 0);
            SendMessageW(dialog.options[3], CB_SETCURSEL, 2, 0);
            SendMessageW(
                hwnd,
                WM_COMMAND,
                if accept { ID_DIALOG_OK } else { ID_DIALOG_CANCEL } as WPARAM,
                0,
            );
            assert!(dialog.done);
            assert_eq!(dialog.result.is_some(), accept);
            if let Some(result) = dialog.result {
                assert_eq!(result.target, ConversionTarget::PlainText);
                assert_eq!(result.text.encoding, 7);
                assert_eq!(result.text.ending, 2);
            }
            DestroyWindow(hwnd);
        }
    }
}

#[test]
#[ignore = "Wymaga programu Pandoc i filtra LibreOffice"]
fn office_document_conversions_with_polish_text() {
    use ConversionTarget::{PlainText,LegacyWord,Html,Word,Epub,Markdown};
    let temp=tempfile::tempdir().unwrap();
    let dir=temp.path();
    let text="Zażółć gęślą jaźń";
    let original=format!("# Łódź\n\n{text}\n\n- Jeden\n- Dwa\n");
    fs::write(dir.join("test.md"), &original).unwrap();
    let cancel=AtomicBool::new(false);
    let convert=|input:&str, output:&str,target| {
        let config=Conversion {clean_pdf:false,text:TextOutput::default(),target,folder:0,keep_both:false};
        convert_one(&dir.join(input),input,&dir.join(output),config,&cancel,&mut None, &mut |_, _| {})
            .unwrap_or_else(|e|panic!("{input} -> {output}: {e}")).0
    };
    for ext in ["rtf","odt"]{
        let source=format!("test.{ext}");
        let ok=std::process::Command::new("pandoc.exe").current_dir(dir)
            .args(["--sandbox","--standalone","test.md","-o",&source]).status().unwrap();
        assert!(ok.success());
        let txt=convert(&source,&format!("z-{ext}.txt"),PlainText);
        assert!(fs::read_to_string(txt).unwrap().contains(text));
    }
    convert("test.md","test.html",Html);
    convert("test.html","test.epub",Epub);
    convert("test.epub","wynik.doc",LegacyWord);
    let original_doc=fs::read(dir.join("wynik.doc")).unwrap();
    assert!(original_doc.starts_with(&[0xd0,0xcf,0x11,0xe0]));
    for target in [PlainText,Html,Markdown,Word,Epub] {
        let path=format!("z-doc.{}",target.extension());
        let p=convert("wynik.doc",&path,target);
        let txt=if target==PlainText{p}else{convert(&path,&format!("{path}.txt"),PlainText)};
        let output=fs::read_to_string(txt).unwrap();
        assert!(output.contains(text),"{path}: {output}");
    }
    assert_eq!(fs::read_to_string(dir.join("test.md")).unwrap(),original);
    assert_eq!(fs::read(dir.join("wynik.doc")).unwrap(),original_doc);
}

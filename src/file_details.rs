use std::ffi::c_void;
use std::io::{BufRead, BufReader};
use std::os::windows::fs::{MetadataExt, OpenOptionsExt};
use std::os::windows::io::AsRawHandle;
use std::path::{Component, Path, PathBuf, Prefix};
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};

use windows::Win32::Foundation::GENERIC_READ;
use windows::Win32::Graphics::Imaging::{
    CLSID_WICImagingFactory, IWICImagingFactory, WICDecodeMetadataCacheOnDemand,
};
use windows::Win32::System::Com::{CLSCTX_INPROC_SERVER, CoCreateInstance};
use windows::core::PCWSTR;
use windows_sys::Win32::Storage::FileSystem::{
    FILE_ATTRIBUTE_RECALL_ON_OPEN, FILE_FLAG_OPEN_REPARSE_POINT,
    FILE_ATTRIBUTE_OFFLINE, FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS, FILE_FLAG_OPEN_NO_RECALL,
    FILE_ATTRIBUTE_REPARSE_POINT, FILE_READ_ATTRIBUTES, FILE_STANDARD_INFO, FileStandardInfo, GetDriveTypeW,
    GetFileInformationByHandleEx, GetVolumePathNameW,
};
use windows_sys::Win32::UI::Input::KeyboardAndMouse::GetFocus;

use super::{
    AppState, BASS_DEVICE_NO_SOUND, BASS_POS_BYTE, BASS_UNICODE, BassBool, BassHandle, BassRuntime,
    ComApartment, EntryKind, HWND, MediaPreviewCommand, MediaPreviewEvent, PanelEntry,
    PanelLocation, PostMessageW, WM_MEDIA_PREVIEW_EVENT, exe_details, format_bytes, fs, io,
    is_media_extension, load_bass_symbol, media_window, path_wide, thread,
};

const BASS_STREAM_DECODE: u32 = 0x20_0000;
const BASS_ATTRIB_BITRATE: u32 = 12;

const OFFLINE: u32 = FILE_ATTRIBUTE_OFFLINE | FILE_ATTRIBUTE_RECALL_ON_OPEN | FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS;
const LINK_OR_OFFLINE: u32 = OFFLINE | FILE_ATTRIBUTE_REPARSE_POINT;
pub(super) const FOLDER_DETAILS: &str = "Oblicz liczbę plików i podfolderów oraz ich łączny rozmiar";
pub(super) const FOLDER_WITH_TEXT: &str = "Oblicz liczbę plików i podfolderów oraz ich łączny rozmiar. W lokalnych dokumentach tekstowych, DOCX i EPUB policz też znaki ze spacjami i wyrazy";

#[repr(C)]
struct ChannelInfo {
    frequency: u32,
    channels: u32,
    flags: u32,
    channel_type: u32,
    original_resolution: u32,
    plugin: u32,
    sample: u32,
    filename: *const u8,
}

type GetAttribute = unsafe extern "system" fn(BassHandle, u32, *mut f32) -> BassBool;
type GetChannelInfo = unsafe extern "system" fn(BassHandle, *mut ChannelInfo) -> BassBool;

pub(super) struct MediaRequest {
    panel: usize,
    entry_path: PathBuf,
    file_path: PathBuf,
    logical_size: Option<u64>,
    manual: bool,
    cancelled: Arc<AtomicBool>,
}

impl AppState {
    pub(super) fn announce_file_details(&mut self, panel: usize, interrupt: bool) {
        let panel_model = &self.panels[panel];
        let Some(entry) = panel_model.selected_entry() else {
            return;
        };
        if can_inspect_folder(entry, &panel_model.location) {
            if let Some(path) = entry.path.clone() {
                self.announce_folder_details(panel, path);
            }
            return;
        }
        let local_file = local_detail_path(entry, &panel_model.location);
        let logical_size = entry.size_bytes;
        let summary = logical_size.map_or_else(
            || "Brak danych o pliku.".to_owned(),
            |bytes| format!("{}.", spoken_size(bytes)),
        );
        if interrupt {
            self.notify(summary);
        } else {
            self.notify_non_interrupting(summary);
        }
        if let (Some((entry_path, file_path)), Some(preview)) = (local_file, &self.media_preview) {
            if let Some(previous) = self.file_details_cancel.take() {
                previous.store(true, Ordering::Relaxed);
            }
            let cancelled = Arc::new(AtomicBool::new(false));
            let audio = is_media_extension(&file_path);
            let request = MediaRequest {
                panel,
                entry_path,
                file_path,
                logical_size,
                manual: interrupt,
                cancelled: cancelled.clone(),
            };
            let dispatched = if audio {
                preview
                    .sender
                    .send(MediaPreviewCommand::InspectFile(request))
                    .is_ok()
            } else {
                let events = preview.event_sender.clone();
                let owner = self.hwnd as usize;
                thread::Builder::new()
                    .spawn(move || {
                        if let Some(details) = request.inspect_non_audio() {
                            let _ = events.send(MediaPreviewEvent::FileInspected(request, details));
                            unsafe { PostMessageW(owner as HWND, WM_MEDIA_PREVIEW_EVENT, 0, 0) };
                        }
                    })
                    .is_ok()
            };
            if dispatched {
                self.file_details_cancel = Some(cancelled);
            }
        }
    }

    fn announce_folder_details(&mut self, panel: usize, path: PathBuf) {
        let Some(preview) = &self.media_preview else { return };
        let events = preview.event_sender.clone();
        let owner = self.hwnd as usize;
        let cancelled = Arc::new(AtomicBool::new(false));
        let request = MediaRequest {
            panel,
            entry_path: path.clone(),
            file_path: path,
            logical_size: None,
            manual: false,
            cancelled: cancelled.clone(),
        };
        let show_hidden = self.view_options.show_hidden;
        let count_text = self.view_options.count_folder_text;
        self.notify_extra_action("Obliczam zawartość folderu");
        let started = thread::Builder::new().name("amigafm-folder-details".into()).spawn(move || {
            let summary = folder_summary(&request.file_path, show_hidden, count_text, &request.cancelled);
            if !request.cancelled.load(Ordering::Relaxed) {
                let details = summary.unwrap_or_else(|_| "Nie można odczytać zawartości folderu.".to_owned());
                if events.send(MediaPreviewEvent::FileInspected(request, details)).is_ok() {
                    unsafe { PostMessageW(owner as HWND, WM_MEDIA_PREVIEW_EVENT, 0, 0) };
                }
            }
        });
        if started.is_ok() {
            self.file_details_cancel = Some(cancelled);
        } else {
            self.notify("Nie można obliczyć zawartości folderu");
        }
    }

    pub(super) fn present_file_details(&mut self, request: MediaRequest, details: &str) {
        if !self
            .file_details_cancel
            .as_ref()
            .is_some_and(|pending| Arc::ptr_eq(pending, &request.cancelled))
        {
            return;
        }
        let panel = &self.panels[request.panel];
        if self.active_panel == request.panel
            && unsafe { GetFocus() } == panel.list_hwnd
            && panel
                .selected_entry()
                .and_then(|entry| entry.path.as_deref())
                == Some(&request.entry_path)
        {
            if panel.selected_entry().is_some_and(|entry| entry.kind == EntryKind::Directory) {
                self.set_status(details.to_owned());
            } else {
                self.set_status(format!("{} {details}", self.status_line));
            }
            self.nvda.speak_non_interrupting(details);
        } else {
            self.file_details_cancel = None;
        }
    }
}

pub(super) fn can_inspect_folder(entry: &PanelEntry, location: &PanelLocation) -> bool {
    entry.kind == EntryKind::Directory
        && !matches!(location, PanelLocation::Remote(_) | PanelLocation::Archive(_))
        && entry.path.as_deref().is_some_and(Path::is_absolute)
}

fn folder_summary(path: &Path, show_hidden: bool, count_text: bool, cancel: &AtomicBool) -> io::Result<String> {
    let metadata = fs::symlink_metadata(path)?;
    if !metadata.is_dir() {
        return Err(io::Error::other("Pozycja nie jest folderem"));
    }
    if metadata.file_attributes() & LINK_OR_OFFLINE != 0 {
        return Ok("Folder jest powiązany lub dostępny tylko online.".to_owned());
    }
    let mut total = super::ItemCounts::default();
    let mut skipped = false;
    let mut articles = (count_text && is_drive_path(path) && is_local_volume(path))
        .then(FolderText::default);
    super::walk_entries_skipping(path, true, show_hidden, cancel, OFFLINE, |path, entry| {
        if entry.is_dir() {
            total.directories += 1;
        } else if entry.is_file() {
            total.files += 1;
            total.bytes = total.bytes.saturating_add(entry.len());
            if let Some(articles) = &mut articles {
                articles.include(&path, &entry, cancel);
            }
        }
        true
    }, |_, _| skipped = true)?;
    let size = format_bytes(total.bytes).replace('.', ",");
    let files = super::pluralized_files(total.files);
    let folders = super::pluralized_directories(total.directories);
    let suffix = if skipped { " Część pozycji pominięto." } else { "" };
    if cancel.load(Ordering::Relaxed) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    let text = articles.map_or_else(String::new, |counts| counts.summary(skipped));
    Ok(format!("{files}, {folders}, {size}.{suffix}{text}"))
}

fn local_detail_path(entry: &PanelEntry, location: &PanelLocation) -> Option<(PathBuf, PathBuf)> {
    if entry.kind != EntryKind::File
        || matches!(
            location,
            PanelLocation::Remote(_) | PanelLocation::Archive(_)
        )
    {
        return None;
    }
    let path = entry.path.as_deref()?;
    let target = entry.link_target.as_deref().unwrap_or(path);
    is_drive_path(target).then(|| (path.to_owned(), target.to_owned()))
}

fn is_drive_path(path: &Path) -> bool {
    path.is_absolute()
        && matches!(path.components().next(), Some(Component::Prefix(prefix))
            if matches!(prefix.kind(), Prefix::Disk(_) | Prefix::VerbatimDisk(_)))
}

pub(super) fn is_local_volume(path: &Path) -> bool {
    const DRIVE_REMOVABLE: u32 = 2;
    const DRIVE_FIXED: u32 = 3;
    const DRIVE_CDROM: u32 = 5;
    const DRIVE_RAMDISK: u32 = 6;
    let parent = path_wide(path.parent().unwrap_or(path));
    let mut root = vec![0u16; 32_768];
    unsafe {
        GetVolumePathNameW(parent.as_ptr(), root.as_mut_ptr(), root.len() as u32) != 0
            && matches!(
                GetDriveTypeW(root.as_ptr()),
                DRIVE_REMOVABLE | DRIVE_FIXED | DRIVE_CDROM | DRIVE_RAMDISK
            )
    }
}

impl MediaRequest {
    fn is_available(&self) -> bool {
        !self.cancelled.load(Ordering::Relaxed) && is_local_volume(&self.file_path)
    }

    fn can_read_content(&self) -> bool {
        fs::metadata(&self.file_path).is_ok_and(|metadata| {
            metadata.is_file()
                && metadata.file_attributes()
                    & OFFLINE
                    == 0
        })
    }

    fn allocation_label(&self) -> Option<String> {
        allocation_label(self.logical_size, allocation_size(&self.file_path)?)
    }

    fn finish(&self, fields: impl Iterator<Item = String>) -> Option<String> {
        let text = fields.collect::<Vec<_>>().join(" ");
        (!self.cancelled.load(Ordering::Relaxed) && !text.is_empty()).then_some(text)
    }

    fn inspect_non_audio(&self) -> Option<String> {
        if !self.is_available() {
            return None;
        }
        let allocation = self.allocation_label();
        let signature = self.manual && exe_details::is_executable(&self.file_path);
        let content = if self.cancelled.load(Ordering::Relaxed) {
            None
        } else if !self.can_read_content() {
            signature.then(|| "Szczegóły podpisu tego pliku są teraz niedostępne.".to_owned())
        } else if signature {
            Some(exe_details::inspect(&self.file_path, &self.cancelled))
        } else if media_window::is_text(&self.file_path) {
            fs::File::open(&self.file_path)
                .and_then(|file| count_text(BufReader::new(file), &self.cancelled))
                .ok().map(|counts| counts.label())
        } else if self.manual {
            match super::document_preview::Format::for_path(&self.file_path) {
                Some(format @ (super::document_preview::Format::Word
                    | super::document_preview::Format::Epub | super::document_preview::Format::Pdf)) => {
                    Some(document_count_label(&self.file_path, format, &self.cancelled)
                        .unwrap_or_else(|_| "Nie można odczytać całej treści do policzenia znaków i wyrazów.".into()))
                }
                _ => image_detail_label(&self.file_path),
            }
        } else {
            image_detail_label(&self.file_path)
        };
        self.finish(allocation.into_iter().chain(content))
    }

    pub(super) fn inspect(&self, playback: Option<&BassRuntime>) -> Option<String> {
        if !self.is_available() {
            return None;
        }
        let allocation = self.allocation_label();
        let audio = unsafe {
            if !self.can_read_content() || self.cancelled.load(Ordering::Relaxed) {
                None
            } else if let Some(bass) = playback {
                read_audio_details(bass, &self.file_path)
            } else if let Ok(bass) = BassRuntime::load(BASS_DEVICE_NO_SOUND) {
                let details = read_audio_details(&bass, &self.file_path);
                bass.shutdown();
                details
            } else {
                None
            }
        };
        self.finish(allocation.into_iter().chain(audio))
    }
}

pub(super) fn inspect_list_path(path: PathBuf, cancelled: Arc<AtomicBool>, manual: bool) -> Option<String> {
    if cancelled.load(Ordering::Acquire) {
        return None;
    }
    let bytes = fs::metadata(&path).ok().filter(|metadata| metadata.is_file())?.len();
    let audio = is_media_extension(&path);
    let request = MediaRequest { panel: 0, entry_path: path.clone(), file_path: path, logical_size: Some(bytes), manual: manual, cancelled: cancelled.clone() };
    let details = if audio { request.inspect(None) } else { request.inspect_non_audio() };
    let size = spoken_size(bytes);
    (!cancelled.load(Ordering::Acquire)).then(|| details.map_or_else(|| format!("{size}."), |details| format!("{size}. {details}")))
}

fn spoken_size(bytes: u64) -> String {
    format_bytes(bytes).replace(".0 ", " ").replace('.', ",")
}

fn allocation_label(logical_size: Option<u64>, allocated: u64) -> Option<String> {
    let size = spoken_size(allocated);
    (logical_size.map(spoken_size).as_ref() != Some(&size)).then(|| format!("{size} na dysku."))
}

fn allocation_size(path: &Path) -> Option<u64> {
    let file = fs::OpenOptions::new()
        .access_mode(FILE_READ_ATTRIBUTES)
        .custom_flags(FILE_FLAG_OPEN_NO_RECALL)
        .open(path)
        .ok()?;
    let mut information = std::mem::MaybeUninit::<FILE_STANDARD_INFO>::uninit();
    unsafe {
        let success = GetFileInformationByHandleEx(
            file.as_raw_handle(),
            FileStandardInfo,
            information.as_mut_ptr().cast(),
            std::mem::size_of::<FILE_STANDARD_INFO>() as u32,
        );
        (success != 0)
            .then(|| information.assume_init().AllocationSize)
            .and_then(|bytes| u64::try_from(bytes).ok())
    }
}

fn is_image(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| {
            matches!(
                extension.to_ascii_lowercase().as_str(),
                "bmp"
                    | "dib"
                    | "gif"
                    | "heic"
                    | "heif"
                    | "ico"
                    | "jpeg"
                    | "jpg"
                    | "jxl"
                    | "png"
                    | "tif"
                    | "tiff"
                    | "webp"
                    | "avif"
            )
        })
}

fn image_dimensions(path: &Path) -> Option<(u32, u32)> {
    unsafe {
        let _apartment = ComApartment::new().ok()?;
        let factory: IWICImagingFactory =
            CoCreateInstance(&CLSID_WICImagingFactory, None, CLSCTX_INPROC_SERVER).ok()?;
        let filename = path_wide(path);
        let decoder = factory
            .CreateDecoderFromFilename(
                PCWSTR(filename.as_ptr()),
                None,
                GENERIC_READ,
                WICDecodeMetadataCacheOnDemand,
            )
            .ok()?;
        let frame = decoder.GetFrame(0).ok()?;
        let (mut width, mut height) = (0, 0);
        frame.GetSize(&mut width, &mut height).ok()?;
        Some((width, height))
    }
}

fn image_detail_label(path: &Path) -> Option<String> {
    is_image(path).then(|| image_dimensions(path)).flatten()
        .map(|(width, height)| format!("{width} na {height} pikseli."))
}

#[derive(Debug, Default)]
struct TextCounts {
    characters: u64,
    words: u64,
    word_in_progress: bool,
}

impl TextCounts {
    fn push(&mut self, text: &str) {
        for character in text.chars() {
            self.characters += 1;
            if character.is_whitespace() {
                self.word_in_progress = false;
            } else if character.is_alphanumeric() && !self.word_in_progress {
                self.words += 1;
                self.word_in_progress = true;
            }
        }
    }

    fn label(&self) -> String {
        fn plural(count: u64, one: &str, few: &str, many: &str) -> String {
            let unit = if count == 1 { one }
                else if (2..=4).contains(&(count % 10)) && !(12..=14).contains(&(count % 100)) { few }
                else { many };
            format!("{count} {unit}")
        }
        format!("{} ze spacjami. {}.",
            plural(self.characters, "znak", "znaki", "znaków"),
            plural(self.words, "wyraz", "wyrazy", "wyrazów"))
    }
}

// Manual folder details must never launch Word or OCR, or read an
// unbounded tree of system logs. Limits affect text only, not the size.
const MAX_FOLDER_DOCUMENTS: usize = 2_000;
const MAX_FOLDER_TEXT_BYTES: u64 = 128 * 1024 * 1024;

#[derive(Default)]
struct FolderText {
    seen: std::collections::HashSet<(u32, [u32; 2])>,
    attempted: usize,
    bytes: u64,
    documents: usize,
    skipped: usize,
    limited: bool,
    total: TextCounts,
}

impl FolderText {
    fn include(&mut self, path: &Path, metadata: &fs::Metadata, cancel: &AtomicBool) {
        use super::document_preview::Format;
        if cancel.load(Ordering::Relaxed) || path.file_name().is_some_and(|s| s.to_string_lossy().starts_with("~$")) {
            return;
        }
        let format = Format::for_path(path);
        if !media_window::is_text(path) && format.is_none() {
            return;
        }
        if metadata.file_attributes() & LINK_OR_OFFLINE != 0
            || matches!(format, Some(Format::LegacyWord | Format::OpenDocument | Format::RichText | Format::Pdf))
        {
            self.skipped += 1;
            return;
        }
        if self.attempted >= MAX_FOLDER_DOCUMENTS || self.bytes.saturating_add(metadata.len()) > MAX_FOLDER_TEXT_BYTES {
            self.limited = true;
            self.skipped += 1;
            return;
        }
        self.attempted += 1;
        if self.read(path, format, cancel).is_err() {
            self.skipped += 1;
        }
    }

    fn read(&mut self, path: &Path, format: Option<super::document_preview::Format>, cancel: &AtomicBool) -> io::Result<()> {
        use super::{document_preview::Format, transfer_io::LocalPathState};
        let file = fs::OpenOptions::new().read(true)
            .custom_flags(FILE_FLAG_OPEN_NO_RECALL | FILE_FLAG_OPEN_REPARSE_POINT)
            .open(path)?;
        let metadata = file.metadata()?;
        if !metadata.is_file() || metadata.file_attributes() & LINK_OR_OFFLINE != 0 {
            return Err(io::ErrorKind::Unsupported.into());
        }
        let snapshot = LocalPathState::read_handle(&file)?;
        let id = snapshot.file_identity().ok_or(io::ErrorKind::Unsupported)?;
        if self.seen.contains(&id) {
            return Ok(());
        }
        if self.bytes.saturating_add(metadata.len()) > MAX_FOLDER_TEXT_BYTES {
            self.limited = true;
            return Err(io::ErrorKind::Unsupported.into());
        }
        self.bytes += metadata.len();
        let counts = match format {
            Some(f @ (Format::Word | Format::Epub)) => book_counts(&file, f, cancel)?,
            _ => count_text(BufReader::new(std::io::Read::take(&file, metadata.len())), cancel)?,
        };
        if snapshot != LocalPathState::read_handle(&file)? {
            return Err(io::Error::other("Plik zmienił się podczas odczytu."));
        }
        self.seen.insert(id);
        self.documents += 1;
        self.total.characters += counts.characters;
        self.total.words += counts.words;
        Ok(())
    }

    fn summary(&self, incomplete: bool) -> String {
        if self.skipped == 0 && self.documents == 0 {
            return String::new();
        }
        let mut result = String::new();
        if self.documents == 0 {
            result.push_str(" Nie udało się policzyć tekstu.");
        } else {
            if incomplete || self.skipped != 0 {
                result.push_str(" Wynik częściowy.");
            }
            result.push_str(&format!(" Dokumentów odczytano {}. {}", self.documents, self.total.label()));
        }
        if self.skipped != 0 {
            result.push_str(&format!(" Pominięto dokumentów {}.", self.skipped));
        }
        if self.limited {
            result.push_str(" Osiągnięto limit odczytu tekstu.");
        }
        result
    }
}

fn book_counts(file: &fs::File, format: super::document_preview::Format, canceled: &AtomicBool) -> io::Result<TextCounts> {
    use super::document_preview::{self, Format};
    let mut counts = TextCounts::default();
    match format {
        Format::Word => counts.push(&document_preview::docx_body_text(file)?),
        Format::Epub => document_preview::visit_epub_text(file, |text| {
            if canceled.load(Ordering::Relaxed) {
                return Err(io::ErrorKind::Interrupted.into());
            }
            counts.word_in_progress = false;
            counts.push(text);
            Ok(())
        })?,
        _ => return Err(io::ErrorKind::Unsupported.into()),
    }
    Ok(counts)
}

fn document_count_label(path: &Path, format: super::document_preview::Format, canceled: &AtomicBool) -> io::Result<String> {
    use super::{document_preview::Format, pdf_import};
    let mut counts = TextCounts::default();
    let mut qualifier = "";
    match format {
        Format::Word | Format::Epub => {
            counts = book_counts(&fs::File::open(path)?, format, canceled)?;
        }
        Format::Pdf => {
            let document = pdf_import::extract(path, canceled)?;
            for page in document.text_pages() {
                counts.word_in_progress = false;
                counts.push(page.trim());
            }
            qualifier = if document.has_unreadable_pages() {
                "W odczytanej części PDF. "
            } else if document.uses_ocr() {
                "Dane z rozpoznanego tekstu PDF. "
            } else { "" };
        }
        _ => return Err(io::ErrorKind::Unsupported.into()),
    }
    Ok(format!("{qualifier}{}", counts.label()))
}

fn count_text(mut reader: impl BufRead, canceled: &AtomicBool) -> io::Result<TextCounts> {
    let mut decoder = encoding_rs::UTF_8.new_decoder();
    let mut buffer = [0; 8192];
    let mut counts = TextCounts::default();
    loop {
        if canceled.load(Ordering::Relaxed) {
            return Err(io::ErrorKind::Interrupted.into());
        }
        let input = reader.fill_buf()?;
        let last = input.is_empty();
        let (result, read, written) =
            decoder.decode_to_utf8_without_replacement(input, &mut buffer, last);
        counts.push(std::str::from_utf8(&buffer[..written]).map_err(io::Error::other)?);
        reader.consume(read);
        match result {
            encoding_rs::DecoderResult::InputEmpty if last => return Ok(counts),
            encoding_rs::DecoderResult::Malformed(..) => {
                return Err(io::ErrorKind::InvalidData.into());
            }
            _ => {}
        }
    }
}

unsafe fn read_audio_details(bass: &BassRuntime, path: &Path) -> Option<String> {
    let filename = path_wide(path);
    let stream = (bass.stream_create_file)(
        0,
        filename.as_ptr().cast::<c_void>(),
        0,
        0,
        BASS_UNICODE | BASS_STREAM_DECODE,
    );
    if stream == 0 {
        return None;
    }
    let mut fields = Vec::new();
    if let Some(transport) = &bass.transport
        && let Some(seconds) = transport.seconds(stream, (transport.length)(stream, BASS_POS_BYTE))
    {
        fields.push(media_window::time(seconds as u64));
    }
    if let Ok(read_attribute) =
        load_bass_symbol::<GetAttribute>(&bass._library, b"BASS_ChannelGetAttribute\0")
    {
        let mut bitrate = 0.0;
        if read_attribute(stream, BASS_ATTRIB_BITRATE, &mut bitrate) != 0
            && bitrate.is_finite()
            && bitrate >= 0.5
        {
            fields.push(format!("{bitrate:.0} kilobitów na sekundę"));
        }
    }
    if let Ok(read_info) =
        load_bass_symbol::<GetChannelInfo>(&bass._library, b"BASS_ChannelGetInfo\0")
    {
        let mut info = std::mem::MaybeUninit::uninit();
        if read_info(stream, info.as_mut_ptr()) != 0 {
            let info = info.assume_init();
            if info.frequency > 0 {
                let khz = format!("{:.3}", f64::from(info.frequency) / 1000.0);
                let khz = khz
                    .trim_end_matches('0')
                    .trim_end_matches('.')
                    .replace('.', ",");
                fields.push(format!("{khz} kHz"));
            }
            match info.channels {
                0 => {}
                1 => fields.push("Mono".to_owned()),
                2 => fields.push("Stereo".to_owned()),
                count => fields.push(format!("{count} kanałów")),
            }
        }
    }
    let _ = (bass.stream_free)(stream);
    (!fields.is_empty()).then(|| format!("{}.", fields.join(". ")))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn equal_spoken_file_sizes_are_reported_only_once() {
        assert_eq!(spoken_size(552 * 1024 - 20), "552 KB");
        assert_eq!(allocation_label(Some(552 * 1024 - 20), 552 * 1024), None);
        assert_eq!(allocation_label(Some(552 * 1024), 552 * 1024), None);
        assert_eq!(allocation_label(Some(551 * 1024), 552 * 1024).as_deref(), Some("552 KB na dysku."));
    }

    #[test]
    fn folder_summary_counts_nested_files_and_uses_the_hidden_option() {
        use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_HIDDEN, SetFileAttributesW};
        let root = super::super::unique_temp_file_path("AmigaFmTests", "folder-details").unwrap();
        fs::create_dir_all(root.join("podfolder")).unwrap();
        fs::write(root.join("jeden.txt"), b"12").unwrap();
        fs::write(root.join("podfolder").join("dwa.txt"), b"345").unwrap();
        let hidden = root.join("ukryty.txt");
        fs::write(&hidden, b"6789").unwrap();
        assert_ne!(unsafe { SetFileAttributesW(path_wide(&hidden).as_ptr(), FILE_ATTRIBUTE_HIDDEN) }, 0);
        let cancel = AtomicBool::new(false);
        let summary = folder_summary(&root, false, true, &cancel).unwrap();
        assert!(summary.starts_with("2 pliki, 1 katalog, "));
        assert!(summary.contains(&format_bytes(5)));
        assert!(summary.ends_with("5 znaków ze spacjami. 2 wyrazy."));
        let summary = folder_summary(&root, true, true, &cancel).unwrap();
        assert!(summary.starts_with("3 pliki, 1 katalog, "));
        assert!(summary.contains(&format_bytes(9)));
        assert!(summary.ends_with("9 znaków ze spacjami. 3 wyrazy."));
        assert!(!folder_summary(&root, true, false, &cancel).unwrap().contains("ze spacjami"));
        fs::remove_dir_all(&root).unwrap();
    }

    #[test]
    fn folder_summary_counts_article_text_once_and_reports_incomplete_results() {
        use std::io::Write;
        let directory = tempfile::tempdir().unwrap();
        let root = directory.path();
        let stop = AtomicBool::new(false);
        let first = root.join("Artykuł.TXT");
        fs::write(&first, "Żółć 😀").unwrap();
        fs::hard_link(&first, root.join("Ten sam tekst.txt")).unwrap();
        fs::write(root.join("~$Notatka.docx"), b"lock").unwrap();
        fs::write(root.join("Zdjęcie.jpg"), b"image").unwrap();
        let second = root.join("Notatka.docx");
        let mut zip = zip::ZipWriter::new(fs::File::create(&second).unwrap());
        zip.start_file("word/document.xml", zip::write::SimpleFileOptions::default()).unwrap();
        zip.write_all(b"<document><body><p><r><t>Ala ma</t></r></p><p><r><t>kota</t></r></p></body></document>").unwrap();
        drop(zip.finish().unwrap());
        let summary = folder_summary(root, false, true, &stop).unwrap();
        assert!(summary.ends_with("Dokumentów odczytano 2. 17 znaków ze spacjami. 4 wyrazy."), "{summary}");
        assert!(!summary.contains("częściowy"));
        fs::write(root.join("Urwany.docx"), b"abc").unwrap();
        fs::write(root.join("Skład.pdf"), b"abc").unwrap();
        let summary = folder_summary(root, false, true, &stop).unwrap();
        assert!(summary.contains("Wynik częściowy."));
        assert!(summary.ends_with("17 znaków ze spacjami. 4 wyrazy. Pominięto dokumentów 2."));
        stop.store(true, Ordering::Relaxed);
        assert_eq!(folder_summary(root, false, true, &stop).unwrap_err().kind(), io::ErrorKind::Interrupted);
    }

    #[test]
    fn folder_summary_skips_large_documents_and_metadata_only_files() {
        use windows_sys::Win32::Storage::FileSystem::SetFileAttributesW;
        let directory = tempfile::tempdir().unwrap();
        let root = directory.path();
        let path = root.join("Próba.txt");
        fs::write(&path, "opis").unwrap();
        let cancel = AtomicBool::new(false);
        assert_ne!(unsafe { SetFileAttributesW(path_wide(&path).as_ptr(), FILE_ATTRIBUTE_OFFLINE) }, 0);
        assert!(folder_summary(root, false, true, &cancel).unwrap().ends_with("Pominięto dokumentów 1."));
        let mut articles = FolderText { attempted: MAX_FOLDER_DOCUMENTS, ..Default::default() };
        let text = root.join("Dostępny.txt");
        fs::write(&text, b"tekst").unwrap();
        articles.include(&text, &fs::metadata(&text).unwrap(), &cancel);
        assert!(articles.summary(false).contains("limit odczytu"));
        assert_eq!(articles.bytes, 0);
    }

    #[test]
    fn text_character_count_supports_bom_and_split_multibyte_sequences() {
        let text = "Żółć 😀\r\n";
        let result = count_text(BufReader::with_capacity(2, "Żółć, biało-czerwony i 3.".as_bytes()), &AtomicBool::new(false)).unwrap();
        assert_eq!(result.words, 4);
        assert!(result.label().ends_with("4 wyrazy."));
        let expected = text.chars().count() as u64;
        let cancel = AtomicBool::new(false);
        let utf8 = [b"\xEF\xBB\xBF".as_slice(), text.as_bytes()].concat();
        let utf16: Vec<_> = [0xff, 0xfe]
            .into_iter()
            .chain(text.encode_utf16().flat_map(u16::to_le_bytes))
            .collect();
        assert_eq!(count_text(BufReader::with_capacity(2, utf8.as_slice()), &cancel).unwrap().characters, expected);
        assert_eq!(count_text(BufReader::with_capacity(3, utf16.as_slice()), &cancel).unwrap().characters, expected);
        assert_eq!(count_text(&[0xC3][..], &cancel).unwrap_err().kind(), io::ErrorKind::InvalidData);
        cancel.store(true, Ordering::Relaxed);
        assert_eq!(count_text(text.as_bytes(), &cancel).unwrap_err().kind(), io::ErrorKind::Interrupted);
    }
}

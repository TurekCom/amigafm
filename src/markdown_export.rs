use base64::{Engine as _, engine::general_purpose::STANDARD};
use pulldown_cmark::{Event, Options, Parser, Tag, TagEnd};
use std::io::{self, Read};
use std::ops::Range;
use std::os::windows::io::AsRawHandle;
use std::os::windows::process::CommandExt;
use std::process::{Command, Stdio};
use std::sync::atomic::{AtomicBool, Ordering};
use std::time::{Duration, Instant};
use std::{env, fs, path::{Path, PathBuf}, thread};
use url::Url;
use windows_sys::Win32::System::JobObjects::AssignProcessToJobObject;

use super::{CREATE_NO_WINDOW_FLAG, document_preview::{self, ConversionTarget, Document, preview_working_file},
    media_window, text_decoding::{Decoded, decode}, worker_process};

pub(super) const ENGINE_REQUIRED: &str = "Konwersja do Worda i EPUB wymaga lokalnego programu Pandoc.";
pub(super) const PREVIEW_ENGINE_REQUIRED: &str = "Podgląd ODT i RTF wymaga lokalnego programu Pandoc.";
pub(super) const OUTPUTS: [ConversionTarget; 3] = [ConversionTarget::Word, ConversionTarget::LegacyWord, ConversionTarget::Epub];
const IMAGE_LIMIT: u64 = 8 * 1024 * 1024;
const MARKDOWN_WITH_IMAGES: usize = 24 * 1024 * 1024;
const OUTPUT_LIMIT: u64 = 48 * 1024 * 1024;
const TIMEOUT: Duration = Duration::from_secs(30);

pub(super) struct Engine(PathBuf);

impl Engine {
    pub(super) fn discover() -> Option<Self> {
        let paths = env::var_os("PATH").unwrap_or_default();
        let local = env::var_os("LOCALAPPDATA").map(PathBuf::from);
        let portable = env::current_exe().ok().and_then(|path| path.parent()
            .map(|directory| directory.join("tools").join("pandoc")));
        let windows_installs = [local.as_ref().map(|directory| directory.join("Pandoc")),
            env::var_os("ProgramFiles").map(|directory| PathBuf::from(directory).join("Pandoc")),
            local.map(|directory| directory.join("AmigaFmNative").join("tools").join("pandoc"))];
        portable.into_iter().chain(env::split_paths(&paths)).chain(windows_installs.into_iter().flatten())
            .filter(|directory| directory.is_absolute())
            .map(|directory| directory.join("pandoc.exe"))
            .find(|path| path.is_file()).map(Self)
    }

    pub(super) fn export(
        &self, source: &Path, staged: &Path, target: ConversionTarget, canceled: &AtomicBool,
    ) -> io::Result<Option<String>> {
        let bytes = media_window::read_prefix(fs::File::open(source)?, document_preview::CONVERSION_LIMIT)?;
        if bytes.len() > document_preview::CONVERSION_LIMIT {
            return Err(io::Error::other(document_preview::CONVERSION_TOO_LONG));
        }
        let Decoded { text, warning } = decode(&bytes, false, false);
        let source_folder = source.parent().and_then(|directory| directory.canonicalize().ok());
        let safe_text = prepare_markdown(&text, source_folder.as_deref(), canceled)?;
        let title = source.file_stem().and_then(|name| name.to_str()).unwrap_or("Dokument");
        self.write_document(
            &safe_text, title, "commonmark_x-raw_html-yaml_metadata_block", staged, target, canceled,
        )?;
        Ok(warning)
    }

    pub(super) fn export_html(
        &self, html: &str, title: &str, staged: &Path, target: ConversionTarget, canceled: &AtomicBool,
    ) -> io::Result<()> {
        let title = Path::new(title).file_stem().and_then(|name| name.to_str()).unwrap_or("Dokument");
        self.write_document(html, title, "html+native_spans-raw_html", staged, target, canceled)
    }

    pub(super) fn preview(&self, bytes: &[u8], title: &str, input_format: &str, canceled: &AtomicBool) -> io::Result<Document> {
        let input = preview_working_file("wejście-dokumentu", |file| io::Write::write_all(file, bytes))?;
        let output = preview_working_file("podgląd-dokumentu.html", |_| Ok(()))?;
        let work = input.path.parent().unwrap();
        let mut command = self.sandboxed_command(work);
        command.args(["--from", input_format, "--to", "html5"])
            .stdin(Stdio::from(fs::File::open(&input.path)?))
            .stdout(Stdio::from(fs::OpenOptions::new().write(true).open(&output.path)?));
        run(&mut command, canceled)?;
        let rendered = media_window::read_prefix(fs::File::open(&output.path)?, document_preview::CONVERSION_LIMIT)?;
        if rendered.len() > document_preview::CONVERSION_LIMIT {
            return Err(io::Error::other("Dokument ma ponad 64 MB tekstu. Otwórz go klawiszem Enter w panelu."));
        }
        let html = String::from_utf8(rendered).map_err(io::Error::other)?;
        document_preview::from_rendered_html(title, html)
    }

    fn sandboxed_command(&self, work: &Path) -> Command {
        let mut command = Command::new(&self.0);
        command.current_dir(work).env_remove("PANDOC_DATA_DIRS")
            .arg("--data-dir").arg(work).arg("--sandbox");
        command
    }

    fn write_document(
        &self, input_text: &str, title: &str, input_format: &str, staged: &Path,
        target: ConversionTarget, canceled: &AtomicBool,
    ) -> io::Result<()> {
        if target == ConversionTarget::LegacyWord {
            let dir = tempfile::tempdir()?;
            let intermediate = dir.path().join("dokument.docx");
            self.write_document(input_text, title, input_format, &intermediate, ConversionTarget::Word, canceled)?;
            let doc = super::office_filter::convert(&fs::read(intermediate)?, true, canceled)?;
            return fs::write(staged, doc);
        }
        let format = match target {
            ConversionTarget::Word => "docx",
            ConversionTarget::Epub => "epub3",
            _ => return Err(io::Error::other("Wybierz Word lub EPUB.")),
        };
        let work = staged.parent().ok_or_else(|| io::Error::other("Brak folderu roboczego konwersji."))?;
        let input = work.join("document-input");
        fs::write(&input, input_text)?;
        let mut command = self.sandboxed_command(work);
        command.args(["--from", input_format, "--to", format, "--metadata=lang:pl-PL"])
            .arg(format!("--metadata=title:{}", escaped_markdown(title)))
            .arg("--output").arg(staged)
            .stdout(Stdio::null())
            .stdin(Stdio::from(fs::File::open(&input)?));
        run(&mut command, canceled)?;
        check_output(staged, target)
    }
}

enum Replacement {
    Image(String),
    Link,
}

fn prepare_markdown(text: &str, directory: Option<&Path>, canceled: &AtomicBool) -> io::Result<String> {
    let options = Options::ENABLE_FOOTNOTES | Options::ENABLE_TABLES | Options::ENABLE_STRIKETHROUGH
        | Options::ENABLE_TASKLISTS | Options::ENABLE_HEADING_ATTRIBUTES;
    let parser = Parser::new_ext(text, options).into_offset_iter();
    let mut pending: Option<(Range<usize>, Replacement, String)> = None;
    let mut output = String::new();
    let mut cursor = 0;
    for (event, range) in parser {
        match (&mut pending, event) {
            (None, Event::Start(Tag::Image { dest_url, .. })) => {
                pending = Some((range, Replacement::Image(dest_url.into_string()), String::new()));
            }
            (None, Event::Start(Tag::Link { dest_url, .. })) if !supported_link(&dest_url) => {
                pending = Some((range, Replacement::Link, String::new()));
            }
            (Some((_, _, label)), Event::Text(text) | Event::Code(text)) => label.push_str(&text),
            (Some((_, _, label)), Event::HardBreak | Event::SoftBreak) => label.push(' '),
            (Some((_, kind, _)), Event::End(tag)) if matches!((&*kind, tag),
                (Replacement::Image(_), TagEnd::Image) | (Replacement::Link, TagEnd::Link)) =>
            {
                if canceled.load(Ordering::Acquire) {
                    return Err(io::ErrorKind::Interrupted.into());
                }
                let (range, kind, label) = pending.take().unwrap();
                output.push_str(&text[cursor..range.start]);
                let label = escaped_markdown(&label);
                match kind {
                    Replacement::Image(url) => {
                        if let Some((mime, bytes)) = directory.and_then(|folder| local_image(folder, &url)) {
                            output.push_str(&format!("![{label}](data:{mime};base64,{})", STANDARD.encode(bytes)));
                        } else {
                            output.push_str(if label.is_empty() { "Obraz" } else { "Obraz: " });
                            output.push_str(&label);
                        }
                    }
                    Replacement::Link => output.push_str(&label),
                }
                if output.len() > MARKDOWN_WITH_IMAGES {
                    return Err(io::Error::other("Łączny rozmiar dokumentu i obrazów jest za duży."));
                }
                cursor = range.end;
            }
            _ => {}
        }
    }
    output.push_str(&text[cursor..]);
    Ok(output)
}

fn supported_link(url: &str) -> bool {
    url.starts_with('#') || Url::parse(url).is_ok_and(|url| matches!(url.scheme(), "https" | "http" | "mailto"))
}

fn escaped_markdown(text: &str) -> String {
    let mut escaped = String::new();
    for ch in text.chars() {
        if ch.is_ascii_punctuation() {
            escaped.push('\\');
        }
        escaped.push(ch);
    }
    escaped
}

fn local_image(directory: &Path, url: &str) -> Option<(&'static str, Vec<u8>)> {
    if url.starts_with(['/', '\\']) || Url::parse(url).is_ok() {
        return None;
    }
    let base = Url::from_directory_path(directory).ok()?;
    let path = base.join(url).ok()?.to_file_path().ok()?.canonicalize().ok()?;
    if !path.starts_with(directory) {
        return None;
    }
    let extension = path.extension()?.to_str()?.to_ascii_lowercase();
    let (format, mime) = match extension.as_str() {
        "png" => (image::ImageFormat::Png, "image/png"),
        "jpg" | "jpeg" => (image::ImageFormat::Jpeg, "image/jpeg"),
        _ => return None,
    };
    let file = fs::File::open(path).ok()?;
    let metadata = file.metadata().ok()?;
    if !metadata.is_file() || metadata.len() > IMAGE_LIMIT {
        return None;
    }
    let mut data = Vec::new();
    file.take(IMAGE_LIMIT + 1).read_to_end(&mut data).ok()?;
    (data.len() as u64 <= IMAGE_LIMIT && image::guess_format(&data).ok()? == format).then_some((mime, data))
}

fn run(command: &mut Command, canceled: &AtomicBool) -> io::Result<()> {
    if canceled.load(Ordering::Acquire) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    let job = worker_process::limit_job(512 * 1024 * 1024)?;
    let mut child = command.creation_flags(CREATE_NO_WINDOW_FLAG).stderr(Stdio::piped()).spawn()
        .map_err(|error| io::Error::other(format!("Nie można uruchomić Pandoca. {error}")))?;
    if unsafe { AssignProcessToJobObject(job.as_raw_handle(), child.as_raw_handle()) } == 0 {
        let error = io::Error::last_os_error();
        let _ = child.kill();
        let _ = child.wait();
        return Err(error);
    }
    let mut stderr = child.stderr.take().unwrap();
    let reader = thread::spawn(move || {
        let mut details = Vec::new();
        stderr.by_ref().take(4096).read_to_end(&mut details)?;
        io::copy(&mut stderr, &mut io::sink())?;
        Ok::<_, io::Error>(details)
    });
    let start = Instant::now();
    let status = loop {
        if canceled.load(Ordering::Acquire) {
            break Err(io::ErrorKind::Interrupted.into());
        }
        if start.elapsed() >= TIMEOUT {
            break Err(io::Error::new(io::ErrorKind::TimedOut, "Konwersja dokumentu trwała zbyt długo."));
        }
        match child.try_wait() {
            Ok(Some(status)) => break Ok(status),
            Ok(None) => thread::sleep(Duration::from_millis(25)),
            Err(error) => break Err(error),
        }
    };
    drop(job);
    let _ = child.wait();
    let details = reader.join().ok().and_then(Result::ok).unwrap_or_default();
    if status?.success() {
        Ok(())
    } else {
        let details = String::from_utf8_lossy(&details);
        let message = details.lines().find(|line| !line.trim().is_empty()).unwrap_or_default();
        Err(io::Error::other(format!("Pandoc nie utworzył dokumentu. {message}")))
    }
}

fn check_output(path: &Path, target: ConversionTarget) -> io::Result<()> {
    let file = fs::File::open(path)?;
    if file.metadata()?.len() > OUTPUT_LIMIT {
        return Err(io::Error::other("Plik wynikowy przekracza rozmiar obsługiwany przez konwersję."));
    }
    let mut archive = zip::ZipArchive::new(file).map_err(io::Error::other)?;
    match target {
        ConversionTarget::Word => {
            archive.by_name("[Content_Types].xml").map_err(io::Error::other)?;
            archive.by_name("word/document.xml").map_err(io::Error::other)?;
        }
        ConversionTarget::Epub => {
            let mut mime = String::new();
            archive.by_name("mimetype").map_err(io::Error::other)?.take(100).read_to_string(&mut mime)?;
            if mime != "application/epub+zip" {
                return Err(io::Error::other("Plik wynikowy nie jest książką EPUB."));
            }
            archive.by_name("META-INF/container.xml").map_err(io::Error::other)?;
        }
        _ => return Err(io::Error::other("Wybrano nieobsługiwany typ dokumentu.")),
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keeps_markdown_semantics_and_discards_external_image_and_non_document_link_targets() {
        let text = "# Rozdział\n\n![Opis](https://example.test/rysunek.png)\n\n[Przykład](https://example.test/) [Lokalny](C:/folder/plik.txt)\n\nTekst[^1].\n\n[^1]: Treść.";
        let result = prepare_markdown(text, None, &AtomicBool::new(false)).unwrap();
        assert!(result.starts_with("# Rozdział"));
        assert!(result.contains("Obraz: Opis"));
        assert!(result.contains("[Przykład](https://example.test/) Lokalny"));
        assert!(result.contains("[^1]: Treść."));
        assert!(!result.contains("rysunek.png"));
        assert!(!result.contains("folder/plik.txt"));
    }

    #[test]
    fn embeds_only_supported_local_images_within_the_source_tree() {
        let base = super::super::unique_temp_file_path("AmigaFmTests", "markdown-images").unwrap();
        let directory = base.join("Źródło");
        fs::create_dir_all(&directory).unwrap();
        let png = STANDARD.decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jX1sAAAAASUVORK5CYII=").unwrap();
        fs::write(directory.join("obraz próbny.png"), &png).unwrap();
        fs::write(base.join("obraz.png"), &png).unwrap();
        let directory = directory.canonicalize().unwrap();
        let result = prepare_markdown(
            "![Próba][obraz]\n\n[obraz]: <obraz próbny.png>\n\n![Obcy](../obraz.png)",
            Some(&directory), &AtomicBool::new(false),
        ).unwrap();
        assert!(result.contains("![Próba](data:image/png;base64,"));
        assert!(result.contains("Obraz: Obcy"));
        assert_eq!(result.matches("data:image/").count(), 1);
        fs::remove_file(directory.join("obraz próbny.png")).unwrap();
        fs::remove_file(base.join("obraz.png")).unwrap();
        fs::remove_dir(directory).unwrap();
        fs::remove_dir(base).unwrap();
    }
}

use windows::Data::Pdf::{PdfDocument, PdfPageRenderOptions};
use windows::Graphics::Imaging::{BitmapAlphaMode, BitmapDecoder, BitmapPixelFormat};
use windows::Media::Ocr::{OcrEngine, OcrLine};
use windows::Storage::Streams::{DataWriter, InMemoryRandomAccessStream};
use windows::Win32::System::WinRT::RO_INIT_MULTITHREADED;

use super::{pdf_import::PageText, pdf_text_layout::{self, OcrWord}, windows_actions::RuntimeApartment};

const RENDER_LONG_SIDE: u32 = 2480;
const MAX_WORDS_PER_PAGE: usize = 24_000;

fn engine() -> Result<OcrEngine, String> {
    OcrEngine::TryCreateFromUserProfileLanguages()
        .or_else(|_| {
            let first = OcrEngine::AvailableRecognizerLanguages()?.GetAt(0)?;
            OcrEngine::TryCreateFromLanguage(&first)
        })
        .map_err(|_| "Nie ma dostępnego języka rozpoznawania tekstu OCR w Windows.".into())
}

pub(super) fn fill_unreadable_pages(bytes: &[u8], pages: &mut [PageText]) -> Result<(), String> {
    let _runtime = RuntimeApartment::initialize(RO_INIT_MULTITHREADED)
        .map_err(|error| format!("Nie udało się uruchomić OCR Windows. {error}"))?;
    let engine = engine()?;
    read_pages(bytes, pages, &engine).map_err(|error| format!("Nie udało się rozpoznać tekstu OCR. {error}"))
}

fn read_pages(bytes: &[u8], pages: &mut [PageText], engine: &OcrEngine) -> windows::core::Result<()> {
    let input = InMemoryRandomAccessStream::new()?;
    let writer = DataWriter::CreateDataWriter(&input.GetOutputStreamAt(0)?)?;
    writer.WriteBytes(bytes)?;
    writer.StoreAsync()?.join()?;
    writer.DetachStream()?;
    drop(writer);
    input.Seek(0)?;
    let document = PdfDocument::LoadFromStreamAsync(&input)?.join()?;
    if document.PageCount()? as usize != pages.len() {
        return Err(windows::core::Error::new(
            windows::core::HRESULT(0x80004005u32 as i32), "Nie zgadza się liczba stron PDF."
        ));
    }

    let limit = OcrEngine::MaxImageDimension()?.min(RENDER_LONG_SIDE);
    for (index, content) in pages.iter_mut().enumerate().filter(|(_, page)| page.text.trim().is_empty()) {
        let page = document.GetPage(index as u32)?;
        let size = page.Size()?;
        let output = InMemoryRandomAccessStream::new()?;
        let options = PdfPageRenderOptions::new()?;
        options.SetIsIgnoringHighContrast(true)?;
        if size.Width >= size.Height {
            options.SetDestinationWidth(limit)?;
        } else {
            options.SetDestinationHeight(limit)?;
        }
        page.RenderWithOptionsToStreamAsync(&output, &options)?.join()?;
        output.Seek(0)?;
        let decoder = BitmapDecoder::CreateAsync(&output)?.join()?;
        let bitmap = decoder.GetSoftwareBitmapConvertedAsync(BitmapPixelFormat::Bgra8, BitmapAlphaMode::Ignore)?.join()?;
        let result = engine.RecognizeAsync(&bitmap)?.join()?;
        let lines = result.Lines()?;
        let angle = result.TextAngle().and_then(|value| value.Value()).unwrap_or_default();
        let mut positions = (angle.abs() <= 4.0).then(Vec::new);
        let mut word_count = 0;
        let mut text = String::new();
        for line in lines {
            let recognized = line.Text()?.to_string_lossy();
            if recognized.trim().is_empty() { continue; }
            if !text.is_empty() { text.push('\n'); }
            text.push_str(recognized.trim());
            if let Some(rows) = &mut positions {
                match positioned_words(&line) {
                    Ok(words) if word_count + words.len() <= MAX_WORDS_PER_PAGE => {
                        word_count += words.len();
                        rows.push(words);
                    }
                    _ => positions = None,
                }
            }
        }
        if !text.is_empty() {
            content.text = positions.and_then(|lines| {
                let width = u32::try_from(bitmap.PixelWidth().ok()?).ok()?;
                pdf_text_layout::ocr_columns(&text, lines, width)
            }).unwrap_or(text);
            content.recognized = true;
        }
    }
    Ok(())
}

fn positioned_words(line: &OcrLine) -> windows::core::Result<Vec<OcrWord>> {
    line.Words()?.into_iter().map(|word| Ok(OcrWord {
        bounds: word.BoundingRect()?,
        text: word.Text()?.to_string_lossy(),
    })).collect()
}

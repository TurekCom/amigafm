use std::io::{BufReader, BufWriter, Write};

use image::codecs::{
    bmp::BmpDecoder,
    jpeg::{JpegDecoder, JpegEncoder},
    png::PngDecoder,
    webp::WebPDecoder,
};
use image::{DynamicImage, ImageDecoder, ImageFormat as Codec, Limits, Rgb, RgbImage};

use super::{Path, fs, io};

#[derive(Clone, Copy, Debug, Eq, PartialEq)]
pub(super) enum ImageFormat {
    Png,
    Jpeg,
    WebP,
    Bmp,
}

impl ImageFormat {
    pub(super) const FORMATS: [Self; 4] = [Self::Png, Self::Jpeg, Self::WebP, Self::Bmp];

    pub(super) fn detect(path: &Path) -> Option<Self> {
        let extension = path.extension()?.to_str()?;
        if extension.eq_ignore_ascii_case("jpeg") {
            return Some(Self::Jpeg);
        }
        Self::FORMATS.into_iter().find(|format| format.extension().eq_ignore_ascii_case(extension))
    }

    pub(super) const fn extension(self) -> &'static str {
        match self {
            Self::Png => "png",
            Self::Jpeg => "jpg",
            Self::WebP => "webp",
            Self::Bmp => "bmp",
        }
    }

    pub(super) const fn label(self) -> &'static str {
        match self {
            Self::Png => "PNG",
            Self::Jpeg => "JPEG (bez przezroczystości)",
            Self::WebP => "WebP (bezstratny)",
            Self::Bmp => "BMP (bez przezroczystości)",
        }
    }
}

pub(super) fn convert(source: &Path, staged: &Path, to: ImageFormat) -> io::Result<()> {
    let from = ImageFormat::detect(source).ok_or_else(|| io::Error::other("Nieobsługiwany typ obrazu."))?;
    let reader = BufReader::new(fs::File::open(source)?);
    let mut limits = Limits::default();
    limits.max_image_width = Some(16384);
    limits.max_image_height = Some(16384);
    limits.max_alloc = Some(192 * 1024 * 1024);
    let mut decoder: Box<dyn ImageDecoder> = match from {
        ImageFormat::Png => {
            let decoder = PngDecoder::with_limits(reader, limits.clone()).map_err(io::Error::other)?;
            if decoder.is_apng().map_err(io::Error::other)? {
                return Err(io::Error::other("Konwersja obsługuje obrazy statyczne. Ten plik PNG jest animowany."));
            }
            Box::new(decoder)
        }
        ImageFormat::WebP => {
            let decoder = WebPDecoder::new(reader).map_err(io::Error::other)?;
            if decoder.has_animation() {
                return Err(io::Error::other("Konwersja obsługuje obrazy statyczne. Ten plik WebP jest animowany."));
            }
            Box::new(decoder)
        }
        ImageFormat::Jpeg => Box::new(JpegDecoder::new(reader).map_err(io::Error::other)?),
        ImageFormat::Bmp => Box::new(BmpDecoder::new(reader).map_err(io::Error::other)?),
    };
    if limits.max_alloc.is_some_and(|maximum| decoder.total_bytes() > maximum) {
        return Err(io::Error::other("Obraz przekracza rozmiar obsługiwany przez konwersję."));
    }
    decoder.set_limits(limits).map_err(io::Error::other)?;
    let orientation = decoder.orientation().map_err(io::Error::other)?;
    let mut image = DynamicImage::from_decoder(decoder).map_err(io::Error::other)?;
    image.apply_orientation(orientation);

    let mut writer = BufWriter::new(fs::File::create(staged)?);
    match to {
        ImageFormat::Png => image.write_to(&mut writer, Codec::Png),
        ImageFormat::WebP => {
            let image = if image.color().has_alpha() {
                DynamicImage::ImageRgba8(image.into_rgba8())
            } else {
                DynamicImage::ImageRgb8(image.into_rgb8())
            };
            image.write_to(&mut writer, Codec::WebP)
        }
        ImageFormat::Jpeg => JpegEncoder::new_with_quality(&mut writer, 90).encode_image(&opaque(image)),
        ImageFormat::Bmp => opaque(image).write_to(&mut writer, Codec::Bmp),
    }.map_err(io::Error::other)?;
    writer.flush()
}

fn opaque(image: DynamicImage) -> RgbImage {
    if !image.color().has_alpha() {
        return image.into_rgb8();
    }
    let pixels = image.into_rgba8();
    RgbImage::from_fn(pixels.width(), pixels.height(), |x, y| {
        let [red, green, blue, alpha] = pixels.get_pixel(x, y).0;
        let alpha = u16::from(alpha);
        Rgb([red, green, blue].map(|channel| ((u16::from(channel) * alpha + 255 * (255 - alpha) + 127) / 255) as u8))
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use image::{ImageEncoder, Rgba, RgbaImage};

    #[test]
    fn image_conversion_applies_orientation_and_keeps_alpha_where_supported() {
        let directory = super::super::unique_temp_file_path("AmigaFmTests", "convert-images").unwrap();
        fs::create_dir(&directory).unwrap();
        let png = directory.join("Łódź.png");
        let webp = directory.join("Łódź.webp");
        let bmp = directory.join("Łódź.bmp");
        let pixel = Rgba([40, 100, 200, 128]);
        RgbaImage::from_pixel(2, 1, pixel).save(&png).unwrap();
        convert(&png, &webp, ImageFormat::WebP).unwrap();
        convert(&png, &bmp, ImageFormat::Bmp).unwrap();
        assert_eq!(image::open(&webp).unwrap().to_rgba8().get_pixel(0, 0), &pixel);
        assert_eq!(image::open(&bmp).unwrap().to_rgb8().get_pixel(0, 0), &Rgb([147, 177, 227]));

        let jpeg = directory.join("Pionowe.jpeg");
        let rotated = directory.join("Pionowe.png");
        let mut encoder = JpegEncoder::new(fs::File::create(&jpeg).unwrap());
        // A little-endian TIFF directory with EXIF orientation 6 (rotate 90 degrees).
        encoder.set_exif_metadata(vec![
            b'I', b'I', 42, 0, 8, 0, 0, 0,
            1, 0, 0x12, 1, 3, 0, 1, 0, 0, 0, 6, 0, 0, 0,
            0, 0, 0, 0,
        ]).unwrap();
        encoder.encode_image(&RgbImage::from_pixel(3, 2, Rgb([33, 125, 210]))).unwrap();
        drop(encoder);
        convert(&jpeg, &rotated, ImageFormat::Png).unwrap();
        assert_eq!(image::open(&rotated).unwrap().to_rgb8().dimensions(), (2, 3));
        for path in [png, webp, bmp, jpeg, rotated] {
            fs::remove_file(path).unwrap();
        }
        fs::remove_dir(directory).unwrap();
    }
}

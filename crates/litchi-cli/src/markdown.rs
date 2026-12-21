//! Markdown image conversion and publication.

use std::fs;
use std::io::{self, Write};
use std::path::{Path, PathBuf};

use litchi_core::atomic::{self, Overwrite};
use litchi_imgconv::{InputFormat, Options, OutputFormat};
use litchi_ops::markdown::MarkdownOutput;
use litchi_ops::{Code, Error, Result};

pub(crate) fn convert_image(mime: &str, data: &[u8]) -> Option<(&'static str, Vec<u8>)> {
    let input = match mime {
        "image/x-pict" => InputFormat::Pict,
        "image/x-wmf" => InputFormat::Wmf,
        "image/x-emf" => InputFormat::Emf,
        _ => return None,
    };
    if input == InputFormat::Emf
        && let Some(png) = wrapped_bitmap(data)
    {
        return Some(("image/png", png));
    }
    let mut image =
        litchi_imgconv::convert_metafile(data, input, OutputFormat::Auto, Options::default())
            .ok()?;
    // Auto classifies EMF records, but EMF+ drawing instructions live in
    // comments. Check the converter's emitted drawing for bitmap-only output.
    if input == InputFormat::Emf
        && image.format == litchi_imgconv::ConvertedFormat::Svg
        && bitmap_drawing(&image.bytes)
    {
        drop(image);
        image =
            litchi_imgconv::convert_metafile(data, input, OutputFormat::Png, Options::default())
                .ok()?;
    }
    Some((image.mime_type, image.bytes))
}

/// Only accept the converter's own PNG image and group elements. Any
/// additional drawing element or nested vector image keeps the SVG.
fn bitmap_drawing(svg: &[u8]) -> bool {
    let Ok(svg) = std::str::from_utf8(svg) else {
        return false;
    };
    let mut painted = false;
    for tag in svg.split('<').skip(1) {
        if tag.starts_with("image ") && tag.contains("href=\"data:image/png;") {
            painted = true;
        } else if !tag.starts_with('/') && !tag.starts_with("svg ") && !tag.starts_with("g ") {
            return false;
        }
    }
    painted
}

/// A single unscaled SRCCOPY can use the DIB encoder directly. This avoids
/// embedding a PNG in SVG, parsing the SVG and then encoding the pixels again.
fn wrapped_bitmap(data: &[u8]) -> Option<Vec<u8>> {
    use litchi_imgconv::emf::{EmfParser, parser::EmfHeader, records::EmrType};
    use litchi_imgconv::metafile_bitmap::{BitmapOp, BitmapSource};
    let header = EmfHeader::parse(data).ok()?;
    if header.num_records != 3 {
        return None;
    }
    let emf = EmfParser::new_compatible(data, &Default::default()).ok()?;
    let [record, end] = emf.records.as_slice() else {
        return None;
    };
    if record.record_type != EmrType::StretchDIBits as u32 || end.record_type != EmrType::Eof as u32
    {
        return None;
    }
    let op = BitmapOp::parse_emf(
        record.record_type,
        &record.data,
        Default::default(),
        Default::default(),
    )
    .ok()?;
    let BitmapSource::Dib(dib) = op.source? else {
        return None;
    };
    let rect = op.source_rect;
    let width = dib.info().width;
    let height = i32::try_from(dib.info().height).ok()?;
    // Some producers round the source width up to a multiple of four pixels.
    if op.rop3.table() != 0xcc
        || op.destination != rect
        || rect.x != 0
        || rect.y != 0
        || !(width..=width.next_multiple_of(4)).contains(&u32::try_from(rect.width).ok()?)
        || rect.height != height
        || header.bounds != (0, 0, rect.width - 1, height - 1)
    {
        return None;
    }
    dib.to_png().ok()
}

pub(crate) fn save(
    path: &Path,
    output: &MarkdownOutput,
    pack: bool,
    force: bool,
) -> Result<PathBuf> {
    let packed = pack && !output.assets.is_empty();
    let path = path.with_extension(if packed { "zip" } else { "md" });
    let parent = path
        .parent()
        .ok_or_else(|| Error::new(Code::InvalidArgument, "expected an output filename"))?;
    let directory = parent.join("assets");
    let mut created = 0;
    let mut made_directory = false;
    let result = atomic::save::<_, atomic::Error, _, _>(
        &path,
        Default::default(),
        if force {
            Overwrite::Replace
        } else {
            Overwrite::Refuse
        },
        |writer| {
            if packed {
                let md = path.with_extension("md");
                let name = md.file_name().and_then(|s| s.to_str()).ok_or_else(|| {
                    io::Error::new(
                        io::ErrorKind::InvalidInput,
                        "expected a UTF-8 archive member name",
                    )
                })?;
                let mut zip = soapberry_zip::ZipArchiveWriter::new(&mut *writer);
                zip.write_stored_file(name, output.text.as_bytes())
                    .map_err(io::Error::other)?;
                for (name, bytes) in &output.assets {
                    zip.write_stored_file(name, bytes)
                        .map_err(io::Error::other)?;
                }
                zip.finish().map_err(io::Error::other)?;
            } else {
                if !output.assets.is_empty() {
                    fs::create_dir(&directory)?;
                    made_directory = true;
                    for (name, bytes) in &output.assets {
                        let mut file = fs::File::create_new(parent.join(name))?;
                        created += 1;
                        file.write_all(bytes)?;
                    }
                }
                writer.write_all(output.text.as_bytes())?;
            }
            writer.flush()?;
            Ok(())
        },
        || Ok(()),
    );
    if let Err(error) = result {
        if made_directory && matches!(error, atomic::Error::Io(_)) {
            for (name, _) in &output.assets[..created] {
                let _ = fs::remove_file(parent.join(name));
            }
            let _ = fs::remove_dir(directory);
        }
        let code = match &error {
            atomic::Error::Io(e) if e.kind() == io::ErrorKind::AlreadyExists => Code::FileExists,
            _ => Code::IoError,
        };
        return Err(Error::new(
            code,
            format!("could not export {}: {error}", path.display()),
        ));
    }
    Ok(path)
}

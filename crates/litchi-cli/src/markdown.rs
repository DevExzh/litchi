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
    let image =
        litchi_imgconv::convert_metafile(data, input, OutputFormat::Auto, Options::default())
            .ok()?;
    Some((image.mime_type, image.bytes))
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
    if path.file_name().is_none()
        || path.is_dir()
        || path
            .as_os_str()
            .as_encoded_bytes()
            .last()
            .is_some_and(|byte| std::path::is_separator(char::from(*byte)))
    {
        return Err(Error::new(
            Code::InvalidArgument,
            format!("expected an output filename, got {}", path.display()),
        ));
    }
    let packed = pack && !output.assets.is_empty();
    let path = path.with_extension(if packed { "zip" } else { "md" });
    let parent = path
        .parent()
        .ok_or_else(|| Error::new(Code::InvalidArgument, "expected an output filename"))?;
    let directory = parent.join("assets");
    let mut failed_path = None;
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
                write_member(&mut zip, name, output.text.as_bytes())?;
                for (name, bytes) in &output.assets {
                    write_member(&mut zip, name, bytes)?;
                }
                zip.finish().map_err(zip_error)?;
            } else {
                if !output.assets.is_empty() {
                    failed_path = Some(directory.clone());
                    match fs::create_dir(&directory) {
                        Ok(()) => made_directory = true,
                        Err(error)
                            if force
                                && error.kind() == io::ErrorKind::AlreadyExists
                                && directory.symlink_metadata()?.is_dir() => {},
                        Err(error) => return Err(error.into()),
                    }
                    for (name, bytes) in &output.assets {
                        let asset = failed_path.insert(parent.join(name));
                        if made_directory {
                            let mut file = fs::File::create_new(asset)?;
                            created += 1;
                            file.write_all(bytes)?;
                        } else {
                            // Publish only the named assets. Atomic replacement rejects
                            // symlinks and leaves any other hard links unchanged.
                            atomic::save::<_, atomic::Error, _, _>(
                                asset,
                                Default::default(),
                                Overwrite::Replace,
                                |file| Ok(file.write_all(bytes)?),
                                || Ok(()),
                            )?;
                        }
                    }
                    failed_path = None;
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
            format!(
                "could not export {}: {error}",
                failed_path.as_deref().unwrap_or(&path).display()
            ),
        ));
    }
    Ok(path)
}

fn zip_error(error: soapberry_zip::Error) -> io::Error {
    io::Error::other(error.to_string())
}

fn write_member(
    zip: &mut soapberry_zip::ZipArchiveWriter<&mut io::BufWriter<fs::File>>,
    name: &str,
    bytes: &[u8],
) -> io::Result<()> {
    use soapberry_zip::{CompressionMethod, time::UtcDateTime};
    let compress = name.ends_with(".md") || name.ends_with(".svg");
    let method = if compress {
        CompressionMethod::Deflate
    } else {
        CompressionMethod::Store
    };
    // Midnight UTC on the first date representable in a ZIP DOS timestamp.
    let (mut entry, config) = zip
        .new_file(name)
        .last_modified(UtcDateTime::from_unix(315_532_800))
        .compression_method(method)
        .start()
        .map_err(zip_error)?;
    let descriptor = if compress {
        let encoder = flate2::write::DeflateEncoder::new(&mut entry, flate2::Compression::fast());
        let mut data = config.wrap(encoder);
        data.write_all(bytes)?;
        let (encoder, descriptor) = data.finish().map_err(zip_error)?;
        encoder.finish()?;
        descriptor
    } else {
        let mut data = config.wrap(&mut entry);
        data.write_all(bytes)?;
        data.finish().map_err(zip_error)?.1
    };
    entry.finish(descriptor).map_err(zip_error)?;
    Ok(())
}

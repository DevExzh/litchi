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
    let image =
        litchi_imgconv::convert_metafile(data, input, OutputFormat::Auto, Options::default())
            .ok()?;
    Some((image.mime_type, image.bytes))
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

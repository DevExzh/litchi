//! Render the current revision once, before another command can change it.
//! Keep only the JSON, never a borrowed node or a complete file per read.

use std::fmt;
use std::io::{self, BufWriter, Write};

use serde::Serialize;
use serde_json::value::RawValue;

use super::{
    BatchCommand as Command, BatchItem, Code, Error, File, Result, aliases, fields, invalid,
    required,
};
use crate::node::{Node, SerializeError, ViewOptions};
use crate::view::Mode;

/// A successful batch read. Serializes as the standalone command's JSON
/// value. The enclosing batch supplies the item index and warnings.
#[derive(Clone, Serialize)]
#[serde(transparent)]
#[non_exhaustive]
pub struct ReadOutput {
    value: Box<RawValue>,
    /// Notices from the reader, including content omitted by a dump.
    #[serde(skip)]
    pub warnings: Box<[Error]>,
}

impl ReadOutput {
    /// Borrow the complete JSON value without serializing it again.
    #[must_use]
    pub fn json(&self) -> &str {
        self.value.get()
    }
}

impl fmt::Debug for ReadOutput {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("ReadOutput")
            .field("bytes", &self.json().len())
            .field("warnings", &self.warnings.len())
            .finish()
    }
}

// Check the cumulative budget during serialization, including inside a
// single deep view. An ordinary read failure discards its partial output.
struct Buffer {
    bytes: Vec<u8>,
    remaining: usize,
}

impl Write for Buffer {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if bytes.len() > self.remaining || self.bytes.try_reserve(bytes.len()).is_err() {
            return Err(io::ErrorKind::OutOfMemory.into());
        }
        self.remaining -= bytes.len();
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

fn serialization(error: impl Into<io::Error>) -> Error {
    if error.into().kind() == io::ErrorKind::OutOfMemory {
        return Error::new(Code::LimitExceeded, "cannot retain the batch read output")
            .with_suggestion("reduce the read depth or split the batch");
    }
    Error::new(Code::InternalError, "serializing the batch result failed")
}

fn node(out: &mut BufWriter<&mut dyn Write>, node: &Node<'_>, options: ViewOptions) -> Result<()> {
    #[cfg(iwork_adapter)]
    if let Some(iwork) = node.as_iwork() {
        iwork.preflight_view(options)?;
    }
    node.view_with(options)
        .serialize_into(&mut serde_json::Serializer::pretty(out))
        .map_err(|error| match error {
            SerializeError::View(error) => error,
            SerializeError::Serializer(error) => serialization(error),
        })
}

pub(super) fn run(
    file: &File,
    command: Command,
    item: &BatchItem<'_>,
    index: usize,
    remaining: &mut usize,
) -> Result<Box<ReadOutput>> {
    let mut buffer = Buffer {
        bytes: Vec::new(),
        remaining: *remaining,
    };
    let sink: &mut dyn Write = &mut buffer;
    let mut out = BufWriter::new(sink);
    let mut warnings = Vec::new();
    let options = || {
        u32::try_from(item.depth.unwrap_or(1))
            .map(|depth| ViewOptions::default().depth(depth))
            .map_err(|_| invalid("depth must be nonnegative"))
    };
    match command {
        Command::Get => {
            fields(item, &["path", "depth"])?;
            let options = options()?;
            node(
                &mut out,
                &file.get(item.path.as_deref().unwrap_or("/"))?,
                options,
            )?;
        },
        Command::Query => {
            fields(item, &["selector", "path", "depth"])?;
            let selector = aliases(
                item.selector.as_deref(),
                item.path.as_deref(),
                "query accepts either selector or path",
            )?;
            let selector = required(selector, "query requires selector or path")?;
            let options = options()?;
            // Emit the count last so the iterator only needs one live node.
            out.write_all(br#"{"results":["#).map_err(serialization)?;
            let mut count = 0usize;
            for found in file.query(selector)? {
                if count != 0 {
                    out.write_all(b",").map_err(serialization)?;
                }
                node(&mut out, &found?, options)?;
                count += 1;
            }
            write!(out, r#"],"matches":{count}}}"#).map_err(serialization)?;
        },
        Command::View => {
            fields(item, &["mode"])?;
            let mode = match &item.mode {
                None => Mode::Text,
                Some(mode) => mode.known().ok_or_else(|| {
                    Error::new(
                        Code::InvalidArgument,
                        format!("unknown view mode `{}`", mode.as_str()),
                    )
                    .with_suggestion("use text, annotated, outline, stats or issues")
                })?,
            };
            #[cfg(feature = "rtf")]
            if matches!(mode, Mode::Text | Mode::Annotated)
                && let File::Rtf(rtf) = file
            {
                warnings.extend(rtf.equation_warning());
            }
            file.view_json(mode)?
                .write_pretty(&mut out)
                .map_err(serialization)?;
        },
        Command::Raw => {
            fields(item, &["part"])?;
            if let Some(name) = &item.part {
                let part = file.raw_wire(name)?;
                let xml = part.text().map_err(|e| {
                    e.with_suggestion("the part is binary; write it to a file with --out")
                })?;
                #[derive(Serialize)]
                #[serde(rename_all = "camelCase")]
                struct Part<'a> {
                    part: &'a str,
                    content_type: &'a str,
                    xml: &'a str,
                }
                let value = Part {
                    part: part.name(),
                    content_type: part.content_type(),
                    xml,
                };
                serde_json::to_writer_pretty(&mut out, &value).map_err(serialization)?;
            } else {
                serde_json::to_writer_pretty(&mut out, &file.parts()?).map_err(serialization)?;
            }
        },
        Command::Validate => {
            fields(item, &[])?;
            crate::view::Json::issues(file.validate()?)
                .write_pretty(&mut out)
                .map_err(serialization)?;
        },
        Command::Dump => {
            fields(item, &["path"])?;
            if item.path.as_deref().is_some_and(|path| path != "/") {
                return Err(Error::new(
                    Code::UnsupportedPath,
                    "dump covers the whole document only",
                )
                .with_suggestion("dump `/` (the default); subtree dumps are not supported yet"));
            }
            let dump = file.dump()?;
            serde_json::to_writer_pretty(&mut out, &dump).map_err(serialization)?;
            warnings.extend_from_slice(dump.warnings());
        },
        _ => unreachable!("only read commands enter this branch"),
    }
    #[cfg(feature = "odt")]
    if (matches!(command, Command::Get)
        && item.path.as_deref().unwrap_or("/") == "/"
        && item.depth != Some(0)
        || matches!(command, Command::Query)
            && item
                .selector
                .as_deref()
                .or(item.path.as_deref())
                .is_some_and(|s| s.eq_ignore_ascii_case("revision")))
        && let Some(warning) = file.odt_family().and_then(|owner| owner.revision_warning())
    {
        warnings.push(warning.clone());
    }
    #[cfg(iwork_adapter)]
    if matches!(command, Command::Get | Command::Query)
        && let Some(warning) = file.iwork().and_then(|owner| owner.view_warning())
    {
        warnings.push(warning.clone());
    }
    out.flush().map_err(serialization)?;
    drop(out);
    let invalid_json = || Error::new(Code::InternalError, "serializing the batch result failed");
    let json = String::from_utf8(buffer.bytes).map_err(|_| invalid_json())?;
    let value = RawValue::from_string(json).map_err(serialization)?;
    *remaining = buffer.remaining;
    Ok(Box::new(ReadOutput {
        value,
        warnings: warnings.into_iter().map(|e| e.with_item(index)).collect(),
    }))
}

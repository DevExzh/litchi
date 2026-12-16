//! Text-only Impress export for the two pre-97 presentation formats.

use super::model::PlaceholderKind;
use litchi_core::FileFormat::{Odp, Ppt};
use litchi_ppt::powerpoint95::Presentation;

use crate::convert::write_limited;
use crate::report::Recorder;
use crate::{Category, Converted, Error, Location, OnLoss, Options, Reason, Result};

/// The export-only feature recognizes an ODP destination only when the
/// complete source can be identified within the input budget. All other
/// sources keep the disabled target's original refusal, even if unreadable.
#[cfg(not(feature = "odp"))]
pub(crate) fn read_candidate(path: &std::path::Path, options: &Options) -> Option<Vec<u8>> {
    use std::io::Read as _;

    let mut file = litchi_core::source::open_input_file(path).ok()?;
    let size = file.metadata().ok()?.len();
    if size > options.limits.max_input_bytes
        || size > litchi_cfb::OleFileLimits::DEFAULT_MAX_INPUT_BYTES
    {
        return None;
    }
    let mut bytes = Vec::new();
    // Reject ZIP and unrelated sources after at most one large CFB sector.
    let mut input = file.by_ref().take(size);
    input.by_ref().take(4096).read_to_end(&mut bytes).ok()?;
    if !litchi_cfb::is_ole_file(&bytes) {
        return None;
    }
    input.read_to_end(&mut bytes).ok()?;
    (bytes.len() as u64 == size && file.metadata().ok()?.len() == size && recognizes(&bytes))
        .then_some(bytes)
}

/// Restrict the export-only feature to recognized pre-97 layouts. In
/// particular, a dual document is always owned by the modern reader.
#[cfg(not(feature = "odp"))]
pub(crate) fn recognizes(input: &[u8]) -> bool {
    let Ok(mut ole) = litchi_cfb::OleFile::open(
        std::io::Cursor::new(input),
        litchi_cfb::OleFileLimits::default(),
    ) else {
        return false;
    };
    let document = &["PowerPoint Document"];
    if ole.exists(&["PP97_DUALSTORAGE", "PowerPoint Document"]) {
        return false;
    }
    if !ole.exists(document) {
        return ole.exists(&["PP40"]);
    }
    let mut prefix = [0; 8];
    ole.exists(&["Header"])
        && ole.exists(&["PersistentStorage Directory"])
        && ole.read_stream_range(document, 0, &mut prefix).is_ok()
        && prefix == [3, 0, 0, 0, 255, 255, 0, 0]
}

pub(crate) fn convert_bytes(input: &[u8], options: &Options) -> Result<Converted<Vec<u8>>> {
    match Presentation::from_bytes_with_options(input, super::ppt_open_options(options)?) {
        Ok(source) => convert(&source, options),
        Err(litchi_ppt::Error::InvalidFormat(_)) => Err(Error::not_implemented(Ppt, Odp)),
        Err(error) => Err(Error::read(Ppt, error)),
    }
}

pub(crate) fn convert(source: &Presentation, options: &Options) -> Result<Converted<Vec<u8>>> {
    if options.on_loss == OnLoss::Fail {
        return Err(crate::route::unverified(Ppt, Odp, Category::Other));
    }
    let mut recorder = Recorder::new(options);
    let deck = super::powerpoint95::read(source, Odp, &mut recorder)?;
    let mut builder = litchi_odp::Builder::new();
    if let Some(metadata) = deck.metadata {
        builder.set_metadata(metadata);
        recorder.degraded(Category::Metadata, Location::Document, Reason::Approximated)?;
    }
    for category in [Category::Shapes, Category::SlideSize] {
        recorder.degraded(category, Location::Document, Reason::Approximated)?;
    }
    for (index, slide) in deck.slides.into_iter().enumerate() {
        let mut title = None;
        let mut text = String::new();
        for shape in slide.shapes {
            let Some(body) = shape.text else { continue };
            let value = body.text().replace('\x0b', "\n");
            if value.trim().is_empty() {
                continue;
            }
            if title.is_none()
                && shape.placeholder.is_some_and(|p| {
                    matches!(
                        p.kind,
                        PlaceholderKind::Title | PlaceholderKind::CenterTitle
                    )
                })
            {
                title = Some(value);
            } else {
                if !text.is_empty() {
                    text.push('\n');
                }
                text.push_str(&value);
            }
        }
        let notes = slide.notes.map(|body| body.text().replace('\x0b', "\n"));
        builder
            .add_slide_element(litchi_odp::Slide {
                index,
                title,
                text,
                notes,
                shapes: Vec::new(),
                transition: None,
                animations: Vec::new(),
                legacy_animation: None,
            })
            .map_err(|error| Error::write(Odp, error))?;
    }
    let output = builder.build().map_err(|error| Error::write(Odp, error))?;
    let bytes = write_limited(
        options,
        |sink| output.write_to(sink),
        |error| Error::write(Odp, error),
    )?;
    if options.verify_output {
        let limits = options.reopen_limits;
        let limits = litchi_odp::SourceLimits::builder()
            .max_input_bytes(limits.max_input_bytes)
            .and_then(|builder| builder.max_entry_bytes(limits.max_entry_bytes))
            .and_then(|builder| builder.max_aggregate_bytes(limits.max_aggregate_bytes))
            .and_then(litchi_odp::SourceLimitsBuilder::build)
            .map_err(|error| Error::write(Odp, error))?;
        let open = litchi_odp::OpenOptions::new().source_limits(limits);
        let reopened = litchi_odp::Package::from_bytes_with_options(&bytes, open)
            .map_err(|error| Error::write(Odp, error))?;
        if reopened
            .slides()
            .map_err(|error| Error::write(Odp, error))?
            .len()
            != source.slide_count()
        {
            return Err(Error::write(
                Odp,
                litchi_core::Error::InvalidFormat(
                    "the ODP slide count changed during export".into(),
                ),
            ));
        }
    }
    Ok(recorder.finish(bytes))
}

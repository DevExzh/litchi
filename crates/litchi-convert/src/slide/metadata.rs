//! Presentation properties shared by OLE and OPC, including the slide-specific counts.

use std::fmt::Write as _;

use litchi_core::{FileFormat, Metadata};
use litchi_ole_common::property_set::{
    self as ole, Binding, SharedPropertySetReader, Stream, Value, document_summary as ds,
};
use litchi_ooxml_common::{custom, properties};
use litchi_opc::{OpcPackage, PackURI};

use crate::error::{Error, Result};
use crate::report::{Category, Location, Reason, Recorder};

fn loss(recorder: &mut Recorder<'_>) -> Result<()> {
    recorder.degraded(
        Category::Metadata,
        Location::Document,
        Reason::NotRepresentable,
    )
}

pub(super) fn read(
    package: &litchi_ppt::Package,
    recorder: &mut Recorder<'_>,
) -> Result<(Metadata, Option<Stream>, Option<Thumbnail>)> {
    let expected = package.source_version().map_err(read_error)?;
    let source = package.shared_ole_file();
    let raw = source
        .readable_metadata()
        .map_err(|e| Error::read(FileFormat::Ppt, litchi_ppt::Error::from(e)))?;
    let minutes = raw
        .edit_time
        .and_then(|d| u32::try_from(d.num_minutes()).ok());
    let mut metadata = Metadata::from(raw);
    metadata.editing_time_minutes = minutes;
    recorder.converted(Category::Metadata, 1);
    let bad = package.unreadable_property_set();
    let read = |binding: Binding, recorder: &mut Recorder<'_>| -> Result<Option<Stream>> {
        if bad == Some(binding.name().as_str()) {
            return Ok(None);
        }
        match source.property_set(binding) {
            Ok(stream) => Ok(Some(stream)),
            Err(litchi_ole_common::Error::Cfb(litchi_cfb::OleError::StreamNotFound)) => Ok(None),
            Err(litchi_ole_common::Error::Cfb(litchi_cfb::OleError::InvalidFormat(_))) => {
                recorder.degraded(
                    Category::Metadata,
                    Location::Document,
                    Reason::UnreadableSource,
                )?;
                Ok(None)
            },
            Err(error) => Err(Error::read(FileFormat::Ppt, litchi_ppt::Error::from(error))),
        }
    };
    let thumbnail = read(Binding::SummaryInformation, recorder)?
        .and_then(|mut stream| stream.remove_section(ole::SUMMARY_INFORMATION_FMTID))
        .and_then(|mut s| s.remove(ole::summary_information::THUMBNAIL))
        .map(|v| Thumbnail::read(v, recorder))
        .transpose()?
        .flatten();
    let document = read(Binding::DocumentSummaryInformation, recorder)?;
    let observed = package.source_version().map_err(read_error)?;
    if expected != observed {
        return Err(read_error(litchi_ppt::Error::Ole(
            litchi_cfb::OleError::SourceChanged { expected, observed },
        )));
    }
    Ok((metadata, document, thumbnail))
}

fn read_error(e: litchi_ppt::Error) -> Error {
    Error::read(FileFormat::Ppt, e)
}

/// Package thumbnail from the SummaryInformation clipboard property.
pub(super) struct Thumbnail {
    name: &'static str,
    mime: &'static str,
    bytes: Vec<u8>,
}

impl Thumbnail {
    fn read(value: Value, recorder: &mut Recorder<'_>) -> Result<Option<Self>> {
        let Value::Clipboard { format, mut data } = value else {
            loss(recorder)?;
            return Ok(None);
        };
        if format == 0 && data.is_empty() {
            return Ok(None);
        }
        let id = data
            .get(..4)
            .and_then(|b| b.try_into().ok())
            .map(u32::from_le_bytes);
        let (name, mime, start) = match (format, id) {
            // A serialized Win16 METAFILEPICT precedes the metafile header.
            (-1, Some(3)) if matches!(data.get(12..16), Some([1 | 2, 0, 9, 0])) => {
                ("thumbnail.wmf", "image/x-wmf", 12)
            },
            (-1, Some(14)) if data.get(44..48) == Some(b" EMF") => {
                ("thumbnail.emf", "image/x-emf", 4)
            },
            (-1, Some(0x333)) if data.get(4..7) == Some(&[255, 216, 255]) => {
                ("thumbnail.jpeg", "image/jpeg", 4)
            },
            (-2, Some(0x5443_4950)) => {
                // A Macintosh clipboard PICT is a picture resource. A standalone
                // PICT file prefixes that resource with a 512-byte file header.
                let mut bytes = vec![0; 512];
                bytes.extend_from_slice(&data[4..]);
                return Ok(Some(Self {
                    name: "thumbnail.pict",
                    mime: "image/x-pict",
                    bytes,
                }));
            },
            _ => {
                loss(recorder)?;
                return Ok(None);
            },
        };
        data.drain(..start);
        Ok(Some(Self {
            name,
            mime,
            bytes: data,
        }))
    }

    pub(super) fn add_to(self, opc: &mut OpcPackage) -> Result<()> {
        let target = format!("docProps/{}", self.name);
        let name = PackURI::new(format!("/{target}")).map_err(write_error)?;
        opc.try_add_part(Box::new(litchi_opc::BlobPart::new(
            name,
            self.mime.to_owned(),
            self.bytes,
        )))
        .map_err(write_error)?;
        opc.rels_mut()
            .get_or_add(litchi_opc::constants::relationship_type::THUMBNAIL, &target);
        Ok(())
    }
}

fn scalar(value: &Value) -> Option<custom::Value> {
    Some(match value {
        Value::Empty => custom::Value::Empty,
        Value::Bool(v) => (*v).into(),
        Value::Lpstr(s) | Value::Lpwstr(s) | Value::Bstr(s) => s.clone().into(),
        Value::I1(v) => i32::from(*v).into(),
        Value::I2(v) => i32::from(*v).into(),
        Value::UI1(v) => i32::from(*v).into(),
        Value::UI2(v) => i32::from(*v).into(),
        Value::I4(v) | Value::Int(v) => (*v).into(),
        Value::I8(v) => (*v).into(),
        Value::UI4(v) | Value::UInt(v) => i64::from(*v).into(),
        Value::UI8(v) => i64::try_from(*v).ok()?.into(),
        Value::R4(v) => (*v).into(),
        Value::R8(v) => (*v).into(),
        Value::Filetime(v) => ole::summary_information::FileTime::from_raw(*v)
            .date_time()?
            .into(),
        _ => return None,
    })
}

pub(super) fn write(
    opc: OpcPackage,
    metadata: Option<Metadata>,
    stream: Option<&Stream>,
    recorder: &mut Recorder<'_>,
) -> Result<OpcPackage> {
    let Some(mut metadata) = metadata else {
        return Ok(opc);
    };
    let mut vectors = String::new();
    // OLE's code page describes the input strings, which are already decoded.
    metadata.codepage = None;
    metadata
        .application
        .get_or_insert_with(|| litchi_core::producer::NAME.to_owned());
    let custom = user_properties(&mut metadata, stream, &mut vectors, recorder)?;
    let summary = stream.and_then(|s| s.section(ole::DOCUMENT_SUMMARY_INFORMATION_FMTID));
    let app = extended(&mut metadata, summary, &mut vectors, recorder)?;
    let published = if let Ok(mut edit) = properties::Edit::new(&opc, custom::Host::PowerPoint) {
        edit.set_metadata(metadata.clone())
            .set_app_props(Some(app.clone()))
            .set_custom_props(custom.clone());
        match edit.commit() {
            Ok(commit) => Some(commit.into_package()),
            Err(
                properties::Error::Refused(_)
                | properties::Error::Invalid(_)
                | properties::Error::Limit { .. },
            ) => salvage(&opc, metadata, app, &custom, recorder)?,
            Err(_) => None,
        }
    } else {
        None
    };
    let Some(mut published) = published else {
        recorder.dropped(
            Category::Metadata,
            Location::Document,
            Reason::NotRepresentable,
        )?;
        return Ok(opc);
    };
    if !vectors.is_empty() {
        // The extended-properties scalar codec leaves these two native
        // vectors to the presentation producer.
        let name = PackURI::new("/docProps/app.xml").map_err(write_error)?;
        let part = published.get_part_mut(&name).map_err(write_error)?;
        let xml = std::str::from_utf8(part.blob()).map_err(write_error)?;
        if let Some(prefix) = xml.strip_suffix("</Properties>") {
            let mut xml = if prefix.contains("xmlns:vt=") {
                prefix.to_owned()
            } else {
                prefix.replacen("<Properties ", "<Properties xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\" ", 1)
            };
            xml.push_str(&vectors);
            xml.push_str("</Properties>");
            part.set_blob(xml.into_bytes());
        }
    }
    Ok(published)
}

fn user_properties(
    metadata: &mut Metadata,
    stream: Option<&Stream>,
    vectors: &mut String,
    recorder: &mut Recorder<'_>,
) -> Result<custom::Props> {
    let mut custom = custom::Props::new();
    if let Some(section) = stream.and_then(|s| s.section(ole::USER_DEFINED_PROPERTIES_FMTID)) {
        let reserved = ole::user_defined::Properties::new(section, Default::default());
        for (name, value) in section.named_properties() {
            if name == ole::user_defined::HYPERLINKS
                && let Some(links) = reserved
                    .as_ref()
                    .ok()
                    .and_then(|p| p.hyperlinks().ok().flatten())
            {
                let _ = write!(
                    vectors,
                    "<HLinks><vt:vector size=\"{}\" baseType=\"variant\">",
                    links.len() * 6
                );
                for link in links.iter() {
                    for value in [
                        link.stored_hash().cast_signed(),
                        link.app(),
                        link.office_art(),
                        link.info(),
                    ] {
                        let _ = write!(vectors, "<vt:variant><vt:i4>{value}</vt:i4></vt:variant>");
                    }
                    for value in [link.target(), link.location()] {
                        let _ = write!(
                            vectors,
                            "<vt:variant><vt:lpwstr>{}</vt:lpwstr></vt:variant>",
                            escaped(value, recorder)?
                        );
                    }
                }
                vectors.push_str("</vt:vector></HLinks>");
                continue;
            }
            if name == ole::user_defined::LINK_BASE
                && let Some(base) = reserved
                    .as_ref()
                    .ok()
                    .and_then(|p| p.link_base().ok().flatten())
            {
                metadata.hyperlink_base = Some(base.value().to_owned());
                continue;
            }
            // MS-OSHARED 2.3.3.2.3 stores this identifier as a terminated
            // UTF-16 string inside a BLOB. OPC has a dedicated identifier.
            if name == "_PID_GUID"
                && let Value::Blob(bytes) = value
                && bytes.len() % 2 == 0
            {
                let units: Vec<_> = bytes
                    .chunks_exact(2)
                    .map(|b| u16::from_le_bytes([b[0], b[1]]))
                    .take_while(|u| *u != 0)
                    .collect();
                if let Ok(guid) = String::from_utf16(&units) {
                    metadata.identifier = Some(guid);
                    continue;
                }
            }
            if scalar(value).is_none_or(|v| custom.insert(name, v).is_err()) {
                loss(recorder)?;
            }
        }
    }
    Ok(custom)
}

fn extended(
    metadata: &mut Metadata,
    summary: Option<&ole::Section>,
    vectors: &mut String,
    recorder: &mut Recorder<'_>,
) -> Result<properties::app::Props> {
    let mut app = properties::app::Props {
        application: metadata.application.clone(),
        ..Default::default()
    };
    if let Some(section) = summary {
        let int = |id| match section.property(id) {
            Some(Value::I4(n)) => Some(*n),
            _ => None,
        };
        let boolean = |id| match section.property(id) {
            Some(Value::Bool(v)) => Some(*v),
            _ => None,
        };
        let string = |id| match section.property(id) {
            Some(Value::Lpwstr(s) | Value::Lpstr(s)) => Some(s.clone()),
            _ => None,
        };
        app.slides = int(ds::SLIDE_COUNT);
        app.notes = int(ds::NOTE_COUNT);
        app.hidden_slides = int(ds::HIDDEN_COUNT);
        app.multimedia_clips = int(ds::MULTIMEDIA_CLIP_COUNT);
        if let Some(raw) = int(ds::VERSION)
            && let Ok(v) = ds::Version::from_raw(raw)
        {
            app.app_version = Some(format!("{}.{:04}", v.major(), v.minor()));
        }
        app.presentation_format = string(ds::PRESENTATION_FORMAT);
        app.paragraphs = int(ds::PARAGRAPH_COUNT);
        app.lines = int(ds::LINE_COUNT);
        app.characters_with_spaces = int(ds::CHARACTER_COUNT_WITH_SPACES);
        app.scale_crop = boolean(ds::SCALE);
        app.shared_doc = boolean(ds::SHARED_DOCUMENT);
        app.links_up_to_date = boolean(ds::LINKS_DIRTY).map(|dirty| !dirty);
        app.hyperlinks_changed = boolean(ds::HYPERLINKS_CHANGED);
        app.hyperlink_base = string(ds::LINK_BASE);
        metadata.content_status = string(ds::CONTENT_STATUS);
        metadata.language = string(ds::LANGUAGE);
        metadata.version = string(ds::DOCUMENT_VERSION);
        if string(ds::CONTENT_TYPE).is_some_and(|s| !s.trim().is_empty()) {
            loss(recorder)?;
        }
        for identifier in section.property_ids() {
            match identifier {
                ds::DIGITAL_SIGNATURE => recorder.dropped(
                    Category::DigitalSignatures,
                    Location::Document,
                    Reason::NotRepresentable,
                )?,
                ds::CODEPAGE
                | ds::CATEGORY
                | ds::PRESENTATION_FORMAT
                | ds::BYTE_COUNT
                | ds::LINE_COUNT
                | ds::PARAGRAPH_COUNT
                | ds::SLIDE_COUNT
                | ds::NOTE_COUNT
                | ds::HIDDEN_COUNT
                | ds::MULTIMEDIA_CLIP_COUNT
                | ds::SCALE
                | ds::HEADING_PAIRS
                | ds::DOCUMENT_PARTS
                | ds::MANAGER
                | ds::COMPANY
                | ds::LINKS_DIRTY
                | ds::CHARACTER_COUNT_WITH_SPACES
                | ds::SHARED_DOCUMENT
                | ds::LINK_BASE
                | ds::HYPERLINKS_CHANGED
                | ds::VERSION
                | ds::CONTENT_TYPE
                | ds::CONTENT_STATUS
                | ds::LANGUAGE
                | ds::DOCUMENT_VERSION => {},
                // MS-OLEPS dictionary, locale and case-sensitivity metadata
                // describe the property set, not document properties.
                0 | 0x8000_0000 | 0x8000_0003 => {},
                _ => {
                    if section
                        .property(identifier)
                        .is_some_and(|v| has_display_value(section.property_name(identifier), v))
                    {
                        loss(recorder)?;
                    }
                },
            }
        }
        if let Some(Value::HeadingPairs(pairs)) = section.property(ds::HEADING_PAIRS) {
            let _ = write!(
                vectors,
                "<HeadingPairs><vt:vector size=\"{}\" baseType=\"variant\">",
                pairs.len() * 2
            );
            for pair in pairs.pairs() {
                let _ = write!(
                    vectors,
                    "<vt:variant><vt:lpstr>{}</vt:lpstr></vt:variant><vt:variant><vt:i4>{}</vt:i4></vt:variant>",
                    escaped(pair.heading(), recorder)?,
                    pair.part_count()
                );
            }
            vectors.push_str("</vt:vector></HeadingPairs>");
        }
        if let Some(Value::DocParts(names)) = section.property(ds::DOCUMENT_PARTS) {
            let _ = write!(
                vectors,
                "<TitlesOfParts><vt:vector size=\"{}\" baseType=\"lpstr\">",
                names.len()
            );
            for name in names.values() {
                let _ = write!(vectors, "<vt:lpstr>{}</vt:lpstr>", escaped(name, recorder)?);
            }
            vectors.push_str("</vt:vector></TitlesOfParts>");
        }
    }
    Ok(app)
}

/// An unknown built-in has a display value if it contains text or the
/// property's dictionary supplies a name. Unnamed binary state has no
/// document-property label in either format.
fn has_display_value(name: Option<&str>, value: &Value) -> bool {
    match value {
        Value::Empty | Value::Null => false,
        Value::Lpstr(s) | Value::Lpwstr(s) | Value::Bstr(s) => !s.trim().is_empty(),
        Value::HeadingPairs(pairs) => !pairs.pairs().is_empty(),
        Value::DocParts(parts) => !parts.values().is_empty(),
        Value::Blob(bytes) if bytes.is_empty() => false,
        _ => name.is_some_and(|s| !s.trim().is_empty()),
    }
}

/// A property can exceed the target's numeric or XML limits. Isolate such
/// values without sacrificing other properties in the same family.
fn salvage(
    opc: &OpcPackage,
    metadata: Metadata,
    app: properties::app::Props,
    custom: &custom::Props,
    recorder: &mut Recorder<'_>,
) -> Result<Option<OpcPackage>> {
    let Ok(mut edit) = properties::Edit::new(opc, custom::Host::PowerPoint) else {
        return Ok(None);
    };
    let mut accepted = Metadata::default();
    macro_rules! admit {
        ($($field:ident),+ $(,)?) => { $(
            if metadata.$field != accepted.$field {
                let mut plan = edit.base().plan();
                plan.set_metadata(Metadata { $field: metadata.$field.clone(), ..Default::default() });
                if plan.finish().is_ok() { accepted.$field = metadata.$field; } else { loss(recorder)?; }
            }
        )+ };
    }
    admit!(
        title,
        subject,
        author,
        keywords,
        description,
        identifier,
        language,
        template,
        last_modified_by,
        revision,
        created,
        modified,
        page_count,
        word_count,
        character_count,
        character_count_with_spaces,
        editing_time_minutes,
        application,
        category,
        company,
        manager,
        content_status,
        version,
        last_printed,
        hyperlink_base,
        security
    );
    let mut app = app;
    for field in [&mut app.presentation_format, &mut app.hyperlink_base] {
        if field
            .as_ref()
            .is_some_and(|s| properties::app::Props::new().template(s).xml().is_err())
        {
            *field = None;
            loss(recorder)?;
        }
    }
    let mut valid_custom = custom::Props::new();
    for (name, value) in custom.iter() {
        let mut single = custom::Props::new();
        if single.insert(name, value.clone()).is_ok()
            && single.validate_for(custom::Host::PowerPoint).is_ok()
        {
            if valid_custom.insert(name, value.clone()).is_err() {
                loss(recorder)?;
            }
        } else {
            loss(recorder)?;
        }
    }
    edit.set_metadata(accepted)
        .set_app_props(Some(app))
        .set_custom_props(valid_custom);
    Ok(edit.commit().ok().map(properties::Commit::into_package))
}

fn write_error(error: impl std::fmt::Display) -> Error {
    Error::write(
        FileFormat::Pptx,
        litchi_pptx::Error::Invalid(error.to_string()),
    )
}

/// Property vectors can hold OLE control characters that XML 1.0 excludes.
fn escaped(value: &str, recorder: &mut Recorder<'_>) -> Result<String> {
    let invalid = |c: char| matches!(c, '\0'..='\u{8}' | '\u{b}' | '\u{c}' | '\u{e}'..='\u{1f}' | '\u{fffe}' | '\u{ffff}');
    if value.contains(invalid) {
        loss(recorder)?;
        Ok(litchi_core::xml::escape_xml(&value.replace(invalid, "�")))
    } else {
        Ok(litchi_core::xml::escape_xml(value))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unknown_builtin_reports_user_visible_content() {
        assert!(has_display_value(
            None,
            &Value::Lpwstr("Review date".into())
        ));
        assert!(has_display_value(Some("Rating"), &Value::I4(3)));
        assert!(!has_display_value(None, &Value::I4(3)));
        assert!(!has_display_value(None, &Value::Null));
    }

    #[test]
    fn property_publication_failure_preserves_the_deck() {
        let mut opc =
            litchi_pptx::authoring::assemble(litchi_pptx::authoring::Deck::default()).unwrap();
        // A non-property part already owns the canonical custom property name.
        let name = PackURI::new("/docProps/custom.xml").unwrap();
        opc.try_add_part(Box::new(litchi_opc::BlobPart::new(
            name,
            "application/octet-stream".to_owned(),
            vec![7],
        )))
        .unwrap();
        let ppt = litchi_ppt::Package::from_bytes(include_bytes!(
            "../../../../test-data/ole/ppt/graph-freeform.ppt"
        ))
        .unwrap();
        let stream = ppt
            .shared_ole_file()
            .property_set(Binding::DocumentSummaryInformation)
            .unwrap();
        let options = crate::Options::new();
        let mut recorder = Recorder::new(&options);
        let deck = write(opc, Some(Metadata::default()), Some(&stream), &mut recorder).unwrap();
        assert!(deck.main_document_part().is_ok());
        assert!(
            recorder
                .finish(())
                .report
                .findings_in(Category::Metadata)
                .any(|f| f.severity == crate::Severity::Dropped)
        );
    }
}

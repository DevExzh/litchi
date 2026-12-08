//! Presentation properties shared by OLE and OPC, including the slide-specific counts.

use std::fmt::Write as _;

use litchi_core::{FileFormat, Metadata};
use litchi_ole_common::property_set::{
    self as ole, Binding, SharedPropertySetReader, Stream, Value, document_summary as ds,
};
use litchi_ooxml_common::{custom, properties};
use litchi_opc::{OpcPackage, PackURI};

use super::model::Deck;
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
    deck: &mut Deck,
    recorder: &mut Recorder<'_>,
) -> Result<Option<Stream>> {
    let source = package.shared_ole_file();
    let raw = source
        .readable_metadata()
        .map_err(|e| Error::read(FileFormat::Ppt, litchi_ppt::Error::from(e)))?;
    let minutes = raw
        .edit_time
        .and_then(|d| u32::try_from(d.num_minutes()).ok());
    let mut metadata = Metadata::from(raw);
    metadata.editing_time_minutes = minutes;
    deck.metadata = Some(metadata);
    recorder.converted(Category::Metadata, 1);
    if package.unreadable_property_set() == Some("\u{5}DocumentSummaryInformation") {
        return Ok(None);
    }
    match source.property_set(Binding::DocumentSummaryInformation) {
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

fn source_property(
    props: &mut custom::Props,
    name: &str,
    value: custom::Value,
    recorder: &mut Recorder<'_>,
) -> Result<()> {
    // A user-defined property can already have this name.
    let mut key = name.to_owned();
    let mut suffix = 1;
    while props.names().any(|s| s.eq_ignore_ascii_case(&key)) {
        suffix += 1;
        key = format!("{name} ({suffix})");
    }
    if props.insert(key, value).is_err() {
        loss(recorder)?;
    }
    Ok(())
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
    let mut custom = custom::Props::new();
    let mut vectors = String::new();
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
    if let Some(codepage) = metadata.codepage.take() {
        source_property(
            &mut custom,
            "OLE Code Page",
            i64::from(codepage).into(),
            recorder,
        )?;
    }
    if let Some(source) = metadata
        .application
        .replace(litchi_core::producer::NAME.to_owned())
        && source != litchi_core::producer::NAME
    {
        source_property(&mut custom, "OLE Application", source.into(), recorder)?;
    }

    let mut app = properties::app::Props {
        application: metadata.application.clone(),
        ..Default::default()
    };
    let summary = stream.and_then(|s| s.section(ole::DOCUMENT_SUMMARY_INFORMATION_FMTID));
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
        if let Some(n) = int(ds::BYTE_COUNT) {
            source_property(&mut custom, "OLE Byte Count", n.into(), recorder)?;
        }
        if let Some(s) = string(ds::CONTENT_TYPE) {
            source_property(&mut custom, "OLE Content Type", s.into(), recorder)?;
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
    let make_edit = || properties::Edit::new(&opc, custom::Host::PowerPoint);
    let mut edit = make_edit().map_err(write_error)?;
    edit.set_metadata(metadata.clone())
        .set_app_props(Some(app))
        .set_custom_props(custom.clone());
    let mut published = match edit.commit() {
        Ok(commit) => commit.into_package(),
        Err(_) => {
            // Isolate an invalid family. A malformed author string, for
            // example, must not also discard the custom properties.
            loss(recorder)?;
            let mut edit = make_edit().map_err(write_error)?;
            edit.set_metadata(metadata);
            let mut result = edit.commit().map_or(opc, properties::Commit::into_package);
            let mut edit =
                properties::Edit::new(&result, custom::Host::PowerPoint).map_err(write_error)?;
            edit.set_custom_props(custom);
            if let Ok(commit) = edit.commit() {
                result = commit.into_package();
            }
            result
        },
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

//! The ODF version a package manifest states.

use super::writer::MANIFEST_NAMESPACE;
use litchi_core::{Error, Result};
use quick_xml::{
    XmlVersion,
    events::{BytesStart, Event},
    name::{Namespace, ResolveResult},
    reader::NsReader,
};

/// The version on the manifest itself or, as ODF 1.2 producers before the
/// final standard wrote it, only on the entry of the package root.
pub(super) fn source_manifest_version(bytes: &[u8]) -> Result<Option<String>> {
    let mut reader = NsReader::from_reader(bytes);
    let mut buffer = Vec::new();
    loop {
        let (namespace, event) = reader
            .read_resolved_event_into(&mut buffer)
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid source manifest XML: {error}"))
            })?;
        match event {
            Event::Start(element) | Event::Empty(element) if matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == MANIFEST_NAMESPACE) => {
                match element.local_name().as_ref() {
                    b"manifest" => {
                        if let Some(version) = attribute(&reader, &element, b"version")? {
                            if !is_known(&version) {
                                return Err(Error::InvalidFormat(format!(
                                    "unsupported source manifest version '{version}'"
                                )));
                            }
                            return Ok(Some(version));
                        }
                    },
                    b"file-entry"
                        if attribute(&reader, &element, b"full-path")?.as_deref() == Some("/") =>
                    {
                        return Ok(attribute(&reader, &element, b"version")?
                            .filter(|version| is_known(version)));
                    },
                    _ => {},
                }
            },
            Event::Eof => return Ok(None),
            _ => {},
        }
        buffer.clear();
    }
}

fn is_known(version: &str) -> bool {
    matches!(version, "1.0" | "1.1" | "1.2" | "1.3" | "1.4")
}

fn attribute(
    reader: &NsReader<&[u8]>,
    element: &BytesStart<'_>,
    name: &[u8],
) -> Result<Option<String>> {
    for raw_attribute in element.attributes() {
        let attribute = raw_attribute.map_err(|error| {
            Error::InvalidFormat(format!("invalid source manifest attribute: {error}"))
        })?;
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == MANIFEST_NAMESPACE)
            && local.as_ref() == name
        {
            return attribute
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                .map(|value| Some(value.into_owned()))
                .map_err(|error| {
                    Error::InvalidFormat(format!("invalid source manifest version: {error}"))
                });
        }
    }
    Ok(None)
}

#[cfg(test)]
mod tests {
    use super::super::{OwnedPackage, PackageWriter, StreamingArchiveLimits};
    use std::collections::HashSet;

    const MIME: &str = "application/vnd.oasis.opendocument.spreadsheet";

    fn package(root: &str, entry: &str) -> OwnedPackage {
        let mut writer =
            soapberry_zip::office::StreamingArchiveWriter::new(StreamingArchiveLimits::default());
        let manifest = format!(
            "<m:manifest xmlns:m=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\"{root}><m:file-entry m:media-type=\"{MIME}\"{entry} m:full-path=\"/\"/><m:file-entry m:media-type=\"text/xml\" m:full-path=\"content.xml\"/></m:manifest>"
        );
        writer.write_stored("mimetype", MIME.as_bytes()).unwrap();
        writer.write_stored("content.xml", b"<content/>").unwrap();
        writer
            .write_stored("META-INF/manifest.xml", manifest.as_bytes())
            .unwrap();
        OwnedPackage::from_bytes(writer.finish_to_bytes().unwrap()).unwrap()
    }

    #[test]
    fn a_rebuilt_manifest_states_the_version_of_its_source() {
        for (root, entry, version) in [
            (" m:version=\"1.2\"", " m:version=\"1.2\"", Some("1.2")),
            ("", " m:version=\"1.2\"", Some("1.2")),
            (" m:version=\"1.4\"", "", Some("1.4")),
            ("", " m:version=\"9\"", None),
            ("", "", None),
        ] {
            let mut writer = PackageWriter::new(StreamingArchiveLimits::default());
            writer.set_mimetype(MIME).unwrap();
            writer
                .add_file("Pictures/new.png", b"a part the source lacks")
                .unwrap();
            writer
                .copy_source_files_from_except(&package(root, entry), &HashSet::new())
                .unwrap();
            let rebuilt = OwnedPackage::from_bytes(writer.finish_to_bytes().unwrap()).unwrap();
            let manifest = rebuilt.get_file("META-INF/manifest.xml").unwrap();
            let manifest = String::from_utf8(manifest).unwrap();
            let stated = version.map(|version| format!("manifest:version=\"{version}\""));
            assert_eq!(
                manifest.matches("manifest:version=").count(),
                if stated.is_some() { 2 } else { 0 },
                "{manifest}"
            );
            assert!(stated.is_none_or(|stated| manifest.contains(&stated)));
        }
    }
}

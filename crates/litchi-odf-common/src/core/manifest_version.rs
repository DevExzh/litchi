//! The ODF version a package manifest states.

use super::{package::OwnedPackage, writer::MANIFEST_NAMESPACE};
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

/// The version to state for a source whose manifest states `stated`.
///
/// Litchi once wrote `1.3` into the manifest of every package that it
/// rebuilt. LibreOffice refuses such a file when its documents state `1.2`,
/// so the version of the documents takes the place of the wrong one.
pub(super) fn repaired(source: &OwnedPackage, stated: String) -> String {
    if stated != "1.3" {
        return stated;
    }
    // The smallest document usually tells that there is nothing to repair.
    for path in ["meta.xml", "styles.xml", "content.xml"] {
        // A package need not have the first two.
        if path != "content.xml" && !source.has_file(path).unwrap_or(true) {
            continue;
        }
        if !source.get_file(path).is_ok_and(|xml| states_1_2(&xml)) {
            return stated;
        }
    }
    "1.2".to_owned()
}

/// The manifest of `source`, or the `edited` one that is to replace it, with
/// the wrong version that litchi wrote repaired; `None` when it has none.
pub(crate) fn repaired_manifest(source: &OwnedPackage, edited: Option<&[u8]>) -> Option<Vec<u8>> {
    let stored;
    let manifest = match edited {
        Some(manifest) => manifest,
        None => {
            stored = source.get_file(crate::constants::ODF_MANIFEST).ok()?;
            &stored
        },
    };
    let manifest = std::str::from_utf8(manifest).ok()?;
    let wrong = "manifest:version=\"1.3\"";
    if !manifest.contains(wrong) {
        return None;
    }
    let version = repaired(source, "1.3".to_owned());
    (version != "1.3").then(|| {
        manifest
            .replace(wrong, &format!("manifest:version=\"{version}\""))
            .into_bytes()
    })
}

fn states_1_2(document: &[u8]) -> bool {
    let mut reader = quick_xml::Reader::from_reader(document);
    loop {
        match reader.read_event() {
            Ok(Event::Start(root) | Event::Empty(root)) => {
                return root.attributes().flatten().any(|attribute| {
                    attribute.key.as_ref() == b"office:version" && *attribute.value == *b"1.2"
                });
            },
            Ok(Event::Eof) | Err(_) => return false,
            Ok(_) => {},
        }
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

    fn package(root: &str, entry: &str, documents: &[(&str, &str)]) -> OwnedPackage {
        let mut writer =
            soapberry_zip::office::StreamingArchiveWriter::new(StreamingArchiveLimits::default());
        let manifest = format!(
            "<m:manifest xmlns:m=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\"{root}><m:file-entry m:media-type=\"{MIME}\"{entry} m:full-path=\"/\"/><m:file-entry m:media-type=\"text/xml\" m:full-path=\"content.xml\"/></m:manifest>"
        );
        writer.write_stored("mimetype", MIME.as_bytes()).unwrap();
        for (name, version) in documents {
            let document =
                format!("<?xml version=\"1.0\"?><office:x office:version=\"{version}\"/>");
            writer.write_stored(name, document.as_bytes()).unwrap();
        }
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
                .copy_source_files_from_except(
                    &package(root, entry, &[("content.xml", "1.4")]),
                    &HashSet::new(),
                )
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

    #[test]
    fn a_manifest_of_1_3_over_documents_of_1_2_is_repaired() {
        let stated = " m:version=\"1.3\"";
        for (documents, version) in [
            (&[("content.xml", "1.2"), ("meta.xml", "1.2")][..], "1.2"),
            (&[("content.xml", "1.2")], "1.2"),
            (&[("content.xml", "1.3"), ("meta.xml", "1.2")], "1.3"),
            (&[("content.xml", "1.2"), ("styles.xml", "1.3")], "1.3"),
            (&[("content.xml", "1.1")], "1.3"),
        ] {
            let source = package(stated, stated, documents);
            let mut writer = PackageWriter::new(StreamingArchiveLimits::default());
            writer.set_mimetype(MIME).unwrap();
            writer.preserve_source_manifest(&source).unwrap();
            writer
                .copy_source_files_from_except(&source, &HashSet::new())
                .unwrap();
            let rebuilt = OwnedPackage::from_bytes(writer.finish_to_bytes().unwrap()).unwrap();
            let manifest = rebuilt.get_file("META-INF/manifest.xml").unwrap();
            let manifest = String::from_utf8(manifest).unwrap();
            let expected = format!(":version=\"{version}\"");
            assert_eq!(manifest.matches(&expected).count(), 2, "{manifest}");
        }
    }

    #[test]
    fn an_edit_of_the_content_repairs_the_copied_manifest() {
        let stated = " manifest:version=\"1.3\"";
        let edit = |version| {
            let mut writer = soapberry_zip::office::StreamingArchiveWriter::new(
                StreamingArchiveLimits::default(),
            );
            let content = |text| {
                format!(
                    "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" office:version=\"{version}\"><office:body><office:spreadsheet>{text}</office:spreadsheet></office:body></office:document-content>"
                )
            };
            let manifest = format!(
                "<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\"{stated}><manifest:file-entry manifest:media-type=\"{MIME}\"{stated} manifest:full-path=\"/\"/><manifest:file-entry manifest:media-type=\"text/xml\" manifest:full-path=\"content.xml\"/></manifest:manifest>"
            );
            writer.write_stored("mimetype", MIME.as_bytes()).unwrap();
            writer
                .write_stored("content.xml", content("").as_bytes())
                .unwrap();
            writer
                .write_stored("META-INF/manifest.xml", manifest.as_bytes())
                .unwrap();
            let source = OwnedPackage::from_bytes(writer.finish_to_bytes().unwrap()).unwrap();
            let same = crate::package::edit::replace_content_xml(&source, &content("")).unwrap();
            assert_eq!(same, source.as_bytes());
            let edited = crate::package::edit::replace_content_xml(&source, &content("x")).unwrap();
            let edited = OwnedPackage::from_bytes(edited).unwrap();
            let changed = edited.get_file("META-INF/manifest.xml").unwrap();
            (manifest, String::from_utf8(changed).unwrap())
        };
        let (before, after) = edit("1.2");
        assert_eq!(after, before.replace("1.3", "1.2"));
        let (before, after) = edit("1.3");
        assert_eq!(after, before);
    }
}

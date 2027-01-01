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

/// Repair the version in the manifest of `source`, or in the edited one that
/// is to replace it. Tells whether it was wrong.
///
/// Litchi once wrote `1.3` into the manifest of every package that it
/// rebuilt. LibreOffice refuses such a file when its documents state `1.2`,
/// so the version of the documents takes the place of the wrong one.
pub(crate) fn repair_manifest(source: &OwnedPackage, manifest: &mut [u8]) -> bool {
    // How litchi began each manifest. Another producer's manifest stays.
    const WRITTEN: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">"#;
    const ROOT: &[u8] = br#"<manifest:file-entry manifest:full-path="/" manifest:version="1.3""#;
    // The smallest document usually tells that there is nothing to repair.
    if !manifest.starts_with(WRITTEN)
        || !states_1_2(source, "meta.xml", true)
        || !states_1_2(source, "styles.xml", true)
        || !states_1_2(source, "content.xml", false)
    {
        return false;
    }
    // Embedded documents have their own versions.
    manifest[WRITTEN.len() - 3] = b'2';
    if let Some(at) = position(manifest, ROOT) {
        manifest[at + ROOT.len() - 2] = b'2';
    }
    true
}

/// Whether the document element, which holds the first such attribute of a
/// document that litchi rewrote, states version 1.2, or the document is
/// missing and `optional`.
#[inline(never)]
fn states_1_2(source: &OwnedPackage, path: &str, optional: bool) -> bool {
    const VERSION: &[u8] = b"office:version=\"";
    match source.get_file(path) {
        Ok(xml) => position(&xml, VERSION)
            .is_some_and(|at| xml[at + VERSION.len()..].starts_with(b"1.2\"")),
        Err(_) => optional && source.has_file(path).is_ok_and(|found| !found),
    }
}

#[inline(never)]
fn position(bytes: &[u8], text: &[u8]) -> Option<usize> {
    bytes.windows(text.len()).position(|part| part == text)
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
        let manifest = format!(
            "<m:manifest xmlns:m=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\"{root}><m:file-entry m:media-type=\"{MIME}\"{entry} m:full-path=\"/\"/><m:file-entry m:media-type=\"text/xml\" m:full-path=\"content.xml\"/></m:manifest>"
        );
        with_manifest(&manifest, &[("content.xml", "1.4")])
    }

    /// A package as litchi rewrote it, with `gap` between two entries.
    fn rewritten(gap: &str, documents: &[(&str, &str)]) -> OwnedPackage {
        let manifest = format!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>{gap}<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\" manifest:version=\"1.3\"><manifest:file-entry manifest:full-path=\"/\" manifest:version=\"1.3\" manifest:media-type=\"{MIME}\"/><manifest:file-entry manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\"/></manifest:manifest>"
        );
        with_manifest(&manifest, documents)
    }

    fn content(version: &str, text: &str) -> String {
        format!(
            "<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" office:version=\"{version}\"><office:body><office:spreadsheet>{text}</office:spreadsheet></office:body></office:document-content>"
        )
    }

    fn with_manifest(manifest: &str, documents: &[(&str, &str)]) -> OwnedPackage {
        let mut writer =
            soapberry_zip::office::StreamingArchiveWriter::new(StreamingArchiveLimits::default());
        writer.write_stored("mimetype", MIME.as_bytes()).unwrap();
        for (name, version) in documents {
            writer
                .write_stored(name, content(version, "").as_bytes())
                .unwrap();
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

    #[test]
    fn embedded_versions_follow_their_directories_when_the_inventory_changes() {
        let manifest = format!(
            r#"<m:manifest xmlns:m="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" m:version="1.4">
            <m:file-entry m:media-type="{MIME}" m:version="1.4" m:full-path="/"/>
            <m:file-entry m:media-type="text/xml" m:full-path="content.xml"/>
            <m:file-entry m:version="1.2" m:media-type="{MIME}" m:full-path="Sheet &amp; Co/"/>
            <m:file-entry m:media-type="text/xml" m:full-path="Sheet &amp; Co/content.xml"/>
            <m:file-entry m:full-path="Sheet &amp; Co/Child/" m:version="1.3" m:media-type="{MIME}"/>
            <m:file-entry m:full-path="Removed/" m:version="1.1" m:media-type="{MIME}"/>
            </m:manifest>"#
        );
        let name = "Sheet & Co/content.xml";
        let source = with_manifest(&manifest, &[("content.xml", "1.4"), (name, "1.2")]);
        let mut writer = PackageWriter::new(StreamingArchiveLimits::default());
        writer.set_mimetype(MIME).unwrap();
        writer
            .copy_source_files_from_except(&source, &HashSet::from(["Removed/".to_owned()]))
            .unwrap();
        let saved = OwnedPackage::from_bytes(writer.finish_to_bytes().unwrap()).unwrap();
        assert_eq!(
            saved.get_file(name).unwrap(),
            source.get_file(name).unwrap()
        );
        let xml = String::from_utf8(saved.get_file("META-INF/manifest.xml").unwrap()).unwrap();
        assert!(xml.contains(r#"full-path="Sheet &amp; Co/" manifest:version="1.2""#));
        assert!(xml.contains(r#"full-path="Sheet &amp; Co/Child/" manifest:version="1.3""#));
        assert_eq!(xml.matches(r#"manifest:version="1.4""#).count(), 2);
        assert!(!xml.contains("Removed/"));
    }

    #[test]
    fn a_manifest_of_1_3_over_documents_of_1_2_is_repaired() {
        for (documents, version) in [
            (&[("content.xml", "1.2"), ("meta.xml", "1.2")][..], "1.2"),
            (&[("content.xml", "1.2")], "1.2"),
            (&[("content.xml", "1.3"), ("meta.xml", "1.2")], "1.3"),
            (&[("content.xml", "1.2"), ("styles.xml", "1.3")], "1.3"),
            (&[("content.xml", "1.1")], "1.3"),
        ] {
            let source = rewritten("", documents);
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
    fn repairing_the_host_does_not_downgrade_an_embedded_document() {
        let source = rewritten("", &[("content.xml", "1.2")]);
        let xml = String::from_utf8(source.get_file("META-INF/manifest.xml").unwrap()).unwrap();
        let embedded = format!(
            r#"<manifest:file-entry manifest:full-path="Object 1/" manifest:version="1.3" manifest:media-type="{MIME}"/>"#
        );
        let mut bytes = xml
            .replace(
                "</manifest:manifest>",
                &format!("{embedded}</manifest:manifest>"),
            )
            .into_bytes();
        assert!(super::repair_manifest(&source, &mut bytes));
        assert!(String::from_utf8(bytes).unwrap().contains(&embedded));
    }

    #[test]
    fn an_edit_of_the_content_repairs_the_copied_manifest() {
        use crate::package::edit::replace_content_xml;
        // Another producer's manifest, here with a line break, stays as it is.
        for (gap, version, repaired) in
            [("", "1.2", true), ("", "1.3", false), ("\n", "1.2", false)]
        {
            let source = rewritten(gap, &[("content.xml", version)]);
            let same = replace_content_xml(&source, &content(version, "")).unwrap();
            assert_eq!(same, source.as_bytes());
            let edited = replace_content_xml(&source, &content(version, "x")).unwrap();
            let edited = OwnedPackage::from_bytes(edited).unwrap();
            let manifest = |package: &OwnedPackage| {
                String::from_utf8(package.get_file("META-INF/manifest.xml").unwrap()).unwrap()
            };
            let mut expected = manifest(&source);
            if repaired {
                expected = expected.replace("=\"1.3\"", "=\"1.2\"");
            }
            assert_eq!(manifest(&edited), expected);
        }
    }
}

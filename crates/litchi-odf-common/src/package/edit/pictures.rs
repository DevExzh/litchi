//! Add picture members without reserializing the producer's manifest.
use super::{MAX_ADDITION_BYTES, preserve};
use crate::{
    constants::ODF_MANIFEST,
    core::{AuthoredXmlFragment, OwnedPackage, XmlSourcePart, XmlSplicePublication},
    drawing::style::escape_attribute,
    media::authoring::validate_payload,
    namespace::MANIFESTNS,
    package::resolve_package_path,
};
use litchi_core::{Error, Result};
use quick_xml::{NsReader, events::Event, name::ResolveResult};
use soapberry_zip::RegeneratedEntry;
use std::collections::HashSet;

/// Append raster images and their manifest entries to an ODF package.
///
/// # Errors
/// Returns an error for conflicting paths, unsupported payloads, or a package
/// whose manifest and existing members cannot be preserved.
pub fn append_pictures(source: &OwnedPackage, pictures: &[(&str, &[u8])]) -> Result<Vec<u8>> {
    if pictures.is_empty() {
        return Ok(source.as_bytes().to_vec());
    }
    let package = source.package()?;
    let mut entries = String::new();
    let mut additions = Vec::new();
    let mut remaining = MAX_ADDITION_BYTES;
    let mut used = HashSet::new();
    for &(path, bytes) in pictures {
        let format = validate_payload(bytes)?;
        if !path.starts_with("Pictures/")
            || resolve_package_path(path)? != path
            || !path
                .strip_suffix(format.extension())
                .is_some_and(|s| s.ends_with('.'))
            || !used.insert(path)
            || package.has_file(path)
            || package.manifest().entries.contains_key(path)
        {
            return Err(Error::InvalidFormat(
                "invalid or duplicate picture path".into(),
            ));
        }
        remaining = remaining.checked_sub(bytes.len()).ok_or_else(|| {
            Error::InvalidFormat("picture additions exceed the package limit".into())
        })?;
        entries.push_str(&format!(
            r#"<m:file-entry xmlns:m="{MANIFESTNS}" m:full-path="{}" m:media-type="{}"/>"#,
            escape_attribute(path),
            format.media_type()
        ));
        additions.push(RegeneratedEntry::new(path, bytes));
    }
    append_manifest(source, entries, additions)
}

pub(super) fn append_manifest(
    source: &OwnedPackage,
    entries: String,
    additions: Vec<RegeneratedEntry>,
) -> Result<Vec<u8>> {
    let part = XmlSourcePart::load(source, ODF_MANIFEST)?;
    let raw = part.bytes();
    let xml = raw.strip_prefix(b"\xef\xbb\xbf").unwrap_or(raw);
    let mut reader = NsReader::from_reader(xml);
    let bad = || Error::InvalidFormat("missing ODF manifest root".into());
    let end = loop {
        let (ns, event) = reader.read_resolved_event().map_err(|_| bad())?;
        match event {
            Event::Start(root)
                if root.local_name().as_ref() == b"manifest"
                    && matches!(ns, ResolveResult::Bound(uri) if uri.as_ref() == MANIFESTNS.as_bytes()) =>
            {
                let range = reader.read_to_end(root.name()).map_err(|_| bad())?;
                break raw.len() - xml.len() + range.end as usize;
            },
            Event::Start(_) | Event::Empty(_) | Event::Eof => return Err(bad()),
            _ => {},
        }
    };
    let proof = part.checked_range(end..end, &[])?;
    let mut publication = XmlSplicePublication::new(part);
    publication.replace(proof, AuthoredXmlFragment::markup(entries.into_bytes())?)?;
    let (_, manifest, _) = publication.assemble()?;
    preserve(source, ODF_MANIFEST, manifest, false, additions, None).ok_or_else(|| {
        Error::Unsupported(
            "cannot preserve package members while appending manifest entries".into(),
        )
    })
}

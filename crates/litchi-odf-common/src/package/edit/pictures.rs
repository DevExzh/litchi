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

pub(super) enum Change<'a> {
    Append(Vec<RegeneratedEntry>),
    Remove(&'a HashSet<String>),
}

/// Publish the content edits before changing the picture inventory.
///
/// # Errors
/// Refuses foreign splices, invalid XML or a failed package rebuild.
#[doc(hidden)]
pub fn publish_picture_splices(
    source: &OwnedPackage,
    mut part: XmlSplicePublication,
    limit: usize,
) -> Result<Vec<u8>> {
    if !part.belongs_to(source) {
        return Err(Error::InvalidFormat("foreign ODF picture splice".into()));
    }
    let (path, bytes) = part.checked_bytes()?;
    if path != crate::constants::ODF_CONTENT {
        return Err(Error::InvalidFormat(
            "expected a content.xml picture splice".into(),
        ));
    }
    if let Some(raw) = preserve(source, path, bytes.to_vec(), false, None) {
        return Ok(raw);
    }
    crate::core::rebuild_package_with_xml_splices(source, vec![part], limit)
}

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
    preserve(
        source,
        ODF_MANIFEST,
        manifest,
        false,
        Some(Change::Append(additions)),
    )
    .ok_or_else(|| {
        Error::Unsupported("cannot preserve package members while adding pictures".into())
    })
}

/// Drop only the picture members whose last reference disappeared in this edit.
///
/// # Errors
/// Returns an error if the retained XML or ZIP members cannot be preserved.
#[cold]
#[inline(never)]
pub fn prune_pictures(bytes: Vec<u8>, removed: &[String]) -> Result<Vec<u8>> {
    if removed.is_empty() {
        return Ok(bytes);
    }
    let source = OwnedPackage::from_bytes(bytes)?;
    let package = source.package()?;
    let mut paths = HashSet::new();
    for removed in removed {
        if let Ok(path) = resolve_package_path(removed)
            && path.starts_with("Pictures/")
            && package.has_file(&path)
            && package
                .manifest()
                .get_media_type(&path)
                .is_some_and(|ty| ty.starts_with("image/"))
        {
            paths.insert(path);
        }
    }
    // Include links in master pages, fills, and embedded object parts. A
    // foreign or damaged part cannot prove that the picture is unused.
    for path in package.files()? {
        if paths.is_empty() {
            return Ok(source.as_bytes().to_vec());
        }
        if path == ODF_MANIFEST || !(path.ends_with(".xml") || path.ends_with(".rdf")) {
            continue;
        }
        let Ok(xml) = package.get_file(&path) else {
            return Ok(source.as_bytes().to_vec());
        };
        let mut reader = quick_xml::Reader::from_reader(xml.as_slice());
        let dir = path.rsplit_once('/').map(|(d, _)| d);
        loop {
            match reader.read_event() {
                Ok(Event::Start(tag) | Event::Empty(tag)) => {
                    for attr in tag.attributes() {
                        let Ok(attr) = attr else {
                            return Ok(source.as_bytes().to_vec());
                        };
                        if !matches!(attr.key.local_name().as_ref(), b"href" | b"resource") {
                            continue;
                        }
                        let Ok(value) = attr.decoded_and_normalized_value(
                            quick_xml::XmlVersion::Implicit1_0,
                            reader.decoder(),
                        ) else {
                            return Ok(source.as_bytes().to_vec());
                        };
                        let href = value.split(['#', '?']).next().unwrap_or_default();
                        let relative;
                        let href = if let Some(d) = dir {
                            relative = format!("{d}/{href}");
                            &relative
                        } else {
                            href
                        };
                        if let Ok(name) = resolve_package_path(href) {
                            paths.remove(&name);
                        }
                    }
                },
                Ok(Event::Eof) => break,
                Err(_) => return Ok(source.as_bytes().to_vec()),
                _ => {},
            }
        }
    }
    if paths.is_empty() {
        return Ok(source.as_bytes().to_vec());
    }
    let part = XmlSourcePart::load(&source, ODF_MANIFEST)?;
    let mut publication = XmlSplicePublication::new(part.clone());
    let raw = part.bytes();
    let xml = raw.strip_prefix(b"\xef\xbb\xbf").unwrap_or(raw);
    let mut reader = NsReader::from_reader(xml);
    let offset = raw.len() - xml.len();
    let bad = || Error::InvalidFormat("invalid ODF picture manifest".into());
    loop {
        let start = offset + reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| bad())?;
        let paired = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag)
                if tag.local_name().as_ref() == b"file-entry"
                    && matches!(reader.resolver().resolve_element(tag.name()).0,ResolveResult::Bound(uri) if uri.as_ref()==MANIFESTNS.as_bytes()) =>
            {
                if let Some(name) = crate::namespace::namespaced_attribute(
                    &reader,
                    &tag,
                    MANIFESTNS.as_bytes(),
                    b"full-path",
                    "manifest",
                )? && paths.contains(&name)
                {
                    if paired {
                        reader.read_to_end(tag.name()).map_err(|_| bad())?;
                    }
                    let range = start..offset + reader.buffer_position() as usize;
                    publication.replace(
                        part.checked_range(range.clone(), &raw[range])?,
                        AuthoredXmlFragment::deletion(),
                    )?;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    let (_, manifest, _) = publication.assemble()?;
    preserve(
        &source,
        ODF_MANIFEST,
        manifest,
        false,
        Some(Change::Remove(&paths)),
    )
    .ok_or_else(|| {
        Error::Unsupported("cannot preserve package members while removing pictures".into())
    })
}

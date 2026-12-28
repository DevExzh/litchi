//! Add picture members without reserializing the producer's manifest.
use super::{
    MAX_ADDITION_BYTES,
    charts::{drop_members, elements, malformed},
    preserve,
};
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

// Excel stores spreadsheet images under media/ when saving as ODS.
fn picture_member(path: &str, mimetype: &str) -> bool {
    path.starts_with("Pictures/")
        || (path.starts_with("media/")
            && matches!(
                mimetype,
                crate::constants::ODF_SPREADSHEET | crate::constants::ODF_SPREADSHEET_TEMPLATE
            ))
}

impl OwnedPackage {
    /// Find identical picture bytes or allocate an unused member name.
    /// The flag is true when the picture is already in the package.
    ///
    /// # Errors
    /// Returns an error if a candidate member cannot be read or the names are exhausted.
    pub fn picture_path(
        &self,
        bytes: &[u8],
        format: crate::media::authoring::Format,
    ) -> Result<(String, bool)> {
        use crate::media::authoring::allocate_picture_path;
        let archive = self.package()?;
        let manifest = archive.manifest();
        for (path, entry) in &manifest.entries {
            if picture_member(path, archive.mimetype())
                && entry.media_type == format.media_type()
                && archive.member_materialized_size(path)? == Some(bytes.len() as u64)
                && archive.get_file(path)? == bytes
            {
                return Ok((path.clone(), true));
            }
        }
        let path = allocate_picture_path(format.extension(), |path| {
            archive.has_file(path) || manifest.entries.contains_key(path)
        })?;
        Ok((path, false))
    }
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
    let mut paths: HashSet<_> = removed
        .iter()
        .filter_map(|removed| resolve_package_path(removed).ok())
        .filter(|path| {
            picture_member(path, package.mimetype())
                && package.has_file(path)
                && package
                    .manifest()
                    .get_media_type(path)
                    .is_some_and(|ty| ty.starts_with("image/"))
        })
        .collect();
    // Include links in master pages, fills, and embedded object parts. A
    // foreign or damaged part cannot prove that the picture is unused.
    for part in package.files()? {
        if part == ODF_MANIFEST || !(part.ends_with(".xml") || part.ends_with(".rdf")) {
            continue;
        }
        let base = part.rsplit_once('/').map_or(".", |(base, _)| base);
        let scan = package.get_file(&part).and_then(|xml| {
            elements(&xml, &mut |reader, tag| {
                for attr in tag.attributes() {
                    let attr = attr.map_err(|_| malformed())?;
                    if !matches!(attr.key.local_name().as_ref(), b"href" | b"resource") {
                        continue;
                    }
                    let value = attr
                        .decoded_and_normalized_value(
                            quick_xml::XmlVersion::Implicit1_0,
                            reader.decoder(),
                        )
                        .map_err(|_| malformed())?;
                    let href = value.split(['#', '?']).next().unwrap_or_default();
                    if let Ok(target) = resolve_package_path(&format!("{base}/{href}")) {
                        paths.remove(&target);
                    }
                }
                Ok(false)
            })
        });
        if scan.is_err() || paths.is_empty() {
            return Ok(source.as_bytes().to_vec());
        }
    }
    if paths.is_empty() {
        return Ok(source.as_bytes().to_vec());
    }
    drop_members(
        &source,
        &|path| paths.contains(path),
        "cannot preserve package members while removing pictures",
    )
}

//! Add picture members without reserializing the producer's manifest.
use super::{
    MAX_ADDITION_BYTES,
    charts::{drop_members, malformed},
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
    if subtract_references(&package, &mut paths).is_err() || paths.is_empty() {
        return Ok(source.as_bytes().to_vec());
    }
    drop_members(
        &source,
        &|path| paths.contains(path),
        "cannot preserve package members while removing pictures",
    )
}

/// Remove live members from the set of candidates. A foreign or damaged
/// part cannot prove that a resource is unused.
pub(super) fn subtract_references(
    package: &crate::core::package::Package<'_>,
    paths: &mut HashSet<String>,
) -> Result<()> {
    let max_directory = paths
        .iter()
        .filter(|p| p.ends_with('/'))
        .map(String::len)
        .max()
        .unwrap_or(0);
    for part in package.files()? {
        let media = package.manifest().get_media_type(&part).unwrap_or_default();
        if part == ODF_MANIFEST || !xml_minifier::audit::package::is_xml_part(&part, media) {
            continue;
        }
        // Relationship targets are relative to the owner, one level
        // above its _rels directory.
        let base = part.rsplit_once('/').map(|(base, name)| {
            if name.ends_with(".rels") {
                base.strip_suffix("/_rels").unwrap_or(base)
            } else {
                base
            }
        });
        let xml = package.get_file(&part)?;
        if !can_name(&xml, paths) {
            continue;
        }
        references(&xml, &mut |value| {
            let href = value.trim().split(['#', '?']).next().unwrap_or_default();
            if href.is_empty() || href.contains(':') {
                return;
            }
            if !href.contains(['/', '%']) && base.is_none() && href.len() >= max_directory {
                paths.remove(href);
                return;
            }
            // An extension can give the package path even in a nested part.
            // A relative link is resolved from that part's own directory.
            let mut used = |path: &str| {
                if let Ok(mut target) = resolve_package_path(path) {
                    paths.remove(&target);
                    if max_directory == 0 {
                        return;
                    }
                    // A link from outside a subdocument to any member keeps
                    // the whole directory. Internal links do not own it.
                    target.push('/');
                    for (at, _) in target
                        .match_indices('/')
                        .take_while(|(i, _)| *i < max_directory)
                    {
                        let dir = &target[..=at];
                        if !part.starts_with(dir) {
                            paths.remove(dir);
                        }
                    }
                }
            };
            used(href);
            if let Some(base) = base {
                used(&format!("{base}/{href}"));
            }
        })?;
        if paths.is_empty() {
            break;
        }
    }
    Ok(())
}

/// Whether a part needs parsing to rule out a link to one of `paths`.
/// Embedded documents can be large and rarely name the candidates. Spellings
/// that hide a name from a plain search always need the parser.
fn can_name(xml: &[u8], paths: &HashSet<String>) -> bool {
    let escaped = |at: usize| {
        xml.get(at + 1..at + 3)
            .is_some_and(|hex| hex.iter().all(u8::is_ascii_hexdigit))
    };
    paths.len() > 8
        || memchr::memchr(0, xml).is_some()
        || memchr::memchr_iter(b'%', xml).any(escaped)
        || memchr::memchr_iter(b'&', xml).any(|at| {
            // An entity nothing defines could stand for any name, so the
            // parser must report it and the file stays.
            !["&amp;", "&lt;", "&gt;", "&quot;", "&apos;"]
                .iter()
                .any(|known| xml[at..].starts_with(known.as_bytes()))
        })
        || ["<![CDATA[", "<!DOCTYPE"]
            .iter()
            .any(|hidden| memchr::memmem::find(xml, hidden.as_bytes()).is_some())
        || paths.iter().any(|path| {
            // Every link to the member or directory ends in its own name or
            // continues below it. Attribute values can fold white space.
            let name = path.trim_end_matches('/').rsplit('/').next();
            let word = name
                .unwrap_or_default()
                .split_whitespace()
                .max_by_key(|word| word.len())
                .unwrap_or_default();
            !word.is_ascii()
                || word.contains(['&', '<', '>', '"', '\''])
                || memchr::memmem::find(xml, word.as_bytes()).is_some()
        })
}

// Extension parts can store paths in character data as well as attributes.
// Read character and entity references together so e.g. A&amp;B stays one path.
fn references(xml: &[u8], visit: &mut dyn FnMut(&str)) -> Result<()> {
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut text = String::new();
    let mut depth = 0usize;
    loop {
        let event = reader.read_event().map_err(|_| malformed())?;
        if !text.is_empty()
            && !matches!(
                event,
                Event::Text(_) | Event::CData(_) | Event::GeneralRef(_)
            )
        {
            visit(&text);
            text.clear();
        }
        match event {
            Event::Start(ref tag) | Event::Empty(ref tag) => {
                depth += usize::from(matches!(event, Event::Start(_)));
                for attr in tag.attributes() {
                    let attr = attr.map_err(|_| malformed())?;
                    if attr.key.as_ref() == b"xml:base" {
                        return Err(malformed());
                    }
                    if attr.key.as_namespace_binding().is_some() {
                        continue;
                    }
                    let value = attr
                        .decoded_and_normalized_value(
                            quick_xml::XmlVersion::Implicit1_0,
                            reader.decoder(),
                        )
                        .map_err(|_| malformed())?;
                    visit(&value);
                }
            },
            Event::Text(value) => {
                text.push_str(std::str::from_utf8(&value).map_err(|_| malformed())?)
            },
            Event::CData(value) => {
                text.push_str(std::str::from_utf8(&value).map_err(|_| malformed())?)
            },
            Event::GeneralRef(value) => crate::core::xml::push_reference(&mut text, &value)?,
            Event::End(_) => depth = depth.checked_sub(1).ok_or_else(malformed)?,
            Event::Eof if depth == 0 => return Ok(()),
            Event::DocType(_) | Event::Eof => return Err(malformed()),
            _ => {},
        }
    }
}

#[cfg(test)]
mod tests {
    use super::can_name;

    #[test]
    fn only_parts_that_can_name_a_candidate_are_parsed() {
        let paths = |path: &str| [path.to_owned()].into();
        let object = paths("Object 1/");
        assert!(!can_name(
            b"<a width='100%' b='&amp;&quot;'>text</a>",
            &object
        ));
        for xml in [
            "<a b='../Object 1'/>",
            "<a b='Object\n1/content.xml'/>",
            "<a b='%4fbject%201'/>",
            "<a b='&#79;bject 1'/>",
            "<a b='&unknown;'/>",
            "<a>Obj<![CDATA[ect 1]]></a>",
            "<!DOCTYPE a><a b='&o;'/>",
            "<\0a\0",
        ] {
            assert!(can_name(xml.as_bytes(), &object), "{xml}");
        }
        for path in ["Pictures/\u{e4}.png", "Pictures/a&b.png", "Pictures/ "] {
            assert!(can_name(b"<a/>", &paths(path)), "{path}");
        }
    }
}

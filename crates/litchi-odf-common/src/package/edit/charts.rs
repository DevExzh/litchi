//! Embedded chart subdocuments and their replacement images.
use super::{
    MAX_ADDITION_BYTES, MAX_CONTENT_REPLACEMENT_BYTES, is_signature_owner_path,
    pictures::append_manifest, preserve,
};
use crate::{
    constants::{ODF_CHART, ODF_CHART_TEMPLATE, ODF_MANIFEST},
    core::{AuthoredXmlFragment, OwnedPackage, XmlSourcePart, XmlSplicePublication},
    namespace::{MANIFESTNS, XLINKNS, namespace_matches, namespaced_attribute},
    package::resolve_package_path,
};
use litchi_core::{Error, Result};
use quick_xml::{
    NsReader,
    events::{BytesStart, Event},
};
use soapberry_zip::RegeneratedEntry;
use std::{collections::HashSet, ops::Range};

/// The styles of a new chart. Excel shows no chart without this part.
const STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"/>"#;

/// Append chart parts and return the package bytes and allocated object directories.
///
/// # Errors
/// Returns an error for malformed chart content, excessive additions or a package
/// whose unrelated members cannot be preserved.
#[cold]
pub fn append_charts(
    source: &OwnedPackage,
    charts: &[&str],
    limits: crate::XmlStreamLimits,
) -> Result<(Vec<u8>, Vec<String>)> {
    let package = source.package()?;
    // Number the new objects after the highest one in use.
    let mut serial = package
        .files()?
        .iter()
        .map(String::as_str)
        .chain(package.manifest().paths())
        .filter_map(|p| {
            let number = p.strip_prefix("Object ")?.split('/').next()?;
            number.parse::<u32>().ok()
        })
        .max()
        .map_or(0, u64::from);
    let mut paths = Vec::new();
    let mut entries = String::new();
    let mut additions = Vec::new();
    let mut remaining = MAX_ADDITION_BYTES;
    for &xml in charts {
        remaining = remaining.checked_sub(xml.len()).ok_or_else(|| {
            Error::InvalidFormat("chart additions exceed the package limit".into())
        })?;
        crate::chart::read(xml, limits)?;
        serial += 1;
        let path = format!("Object {serial}");
        for (suffix, media) in [
            ("", ODF_CHART),
            ("content.xml", "text/xml"),
            ("styles.xml", "text/xml"),
        ] {
            entries.push_str(&format!(r#"<m:file-entry xmlns:m="{MANIFESTNS}" m:full-path="{path}/{suffix}" m:media-type="{media}"/>"#));
        }
        additions.push(RegeneratedEntry::new(
            format!("{path}/content.xml"),
            xml.as_bytes(),
        ));
        additions.push(RegeneratedEntry::new(
            format!("{path}/styles.xml"),
            STYLES.as_bytes(),
        ));
        paths.push(path);
    }
    let bytes = append_manifest(source, entries, additions).map_err(|error| match error {
        Error::Unsupported(reason) => unpreserved(source, &reason),
        other => other,
    })?;
    Ok((bytes, paths))
}

/// Whether the manifest lists a chart under this object directory.
#[must_use]
pub fn is_chart(manifest: &crate::core::Manifest, object: &str) -> bool {
    matches!(
        manifest
            .get_media_type(&format!("{object}/"))
            .or_else(|| manifest.get_media_type(object)),
        Some(ODF_CHART | ODF_CHART_TEMPLATE)
    )
}

/// Why a package edit cannot keep the other members.
fn unpreserved(source: &OwnedPackage, other: &str) -> Error {
    let signed = source
        .package()
        .and_then(|package| package.files())
        .is_ok_and(|files| files.iter().any(|p| is_signature_owner_path(p)));
    let reason = if signed {
        "editing the chart would invalidate the package signature"
    } else {
        other
    };
    Error::Unsupported(reason.into())
}

pub(super) fn malformed() -> Error {
    Error::InvalidFormat("invalid XML while checking the references of package members".into())
}

/// Visit every start tag and return the extents of the elements it picks.
#[inline(never)]
pub(super) fn elements(
    xml: &[u8],
    pick: &mut dyn FnMut(&NsReader<&[u8]>, &BytesStart<'_>) -> Result<bool>,
) -> Result<Vec<Range<usize>>> {
    let mut reader = NsReader::from_reader(xml);
    let mut picked = Vec::new();
    loop {
        let start = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|_| malformed())?;
        let full = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if pick(&reader, &tag)? {
                    if full {
                        reader.read_to_end(tag.name()).map_err(|_| malformed())?;
                    }
                    picked.push(start..reader.buffer_position() as usize);
                }
            },
            Event::Eof => return Ok(picked),
            _ => {},
        }
    }
}

/// Drop chart directories and previews that nothing refers to any more, after
/// their host frames are gone. Each chart is its content path and its preview.
///
/// # Errors
/// Returns an error for an invalid object path or an unsafe package edit.
#[cold]
pub fn remove_chart_parts(
    source: &OwnedPackage,
    charts: &[(String, Option<String>)],
) -> Result<Vec<u8>> {
    let package = source.package()?;
    let manifest = package.manifest();
    // The object directories without their slash, and the preview images.
    let mut objects = Vec::new();
    let mut images = Vec::new();
    for (path, preview) in charts {
        let root = path
            .strip_suffix("/content.xml")
            .filter(|root| !root.is_empty() && is_chart(manifest, root))
            .ok_or_else(malformed)?;
        if resolve_package_path(root)? != root {
            return Err(malformed());
        }
        // Frames can share an object. One use elsewhere has to keep it.
        if !objects.iter().any(|object| object == root) {
            objects.push(root.to_owned());
        }
        images.extend(
            preview
                .as_deref()
                .and_then(|p| resolve_package_path(p).ok())
                .filter(|p| {
                    p.starts_with("ObjectReplacements/")
                        || (p.starts_with("Pictures/")
                            && manifest
                                .get_media_type(p)
                                .is_some_and(|s| s.starts_with("image/")))
                }),
        );
    }
    let owner = |objects: &[String], path: &str| {
        objects.iter().position(|dir| {
            path.strip_prefix(dir.as_str())
                .is_some_and(|rest| rest.is_empty() || rest.starts_with('/'))
        })
    };
    let files = package.files()?;
    let all = objects.clone();
    // A preview and its object can be shared independently, even across sheets.
    for part in &files {
        if !part.ends_with(".xml") || part.starts_with("META-INF/") || owner(&all, part).is_some() {
            continue;
        }
        let base = part.rsplit_once('/').map_or(".", |(base, _)| base);
        elements(&package.get_file(part)?, &mut |reader, tag| {
            let Some(href) =
                namespaced_attribute(reader, tag, XLINKNS.as_bytes(), b"href", "ODF link")?
            else {
                return Ok(false);
            };
            let href = href.split(['#', '?']).next().unwrap_or_default();
            if let Ok(target) = resolve_package_path(&format!("{base}/{href}")) {
                if let Some(used) = owner(&objects, &target) {
                    objects.swap_remove(used);
                }
                images.retain(|image| *image != target);
            }
            Ok(false)
        })?;
    }
    if objects.is_empty() && images.is_empty() {
        return Ok(source.as_bytes().to_vec());
    }
    drop_members(
        source,
        &|p| images.iter().any(|i| i == p) || owner(&objects, p).is_some(),
        "cannot preserve package members while removing a chart",
    )
}

/// Remove the members that `remove` picks together with their manifest entries.
#[inline(never)]
pub(super) fn drop_members(
    source: &OwnedPackage,
    remove: &dyn Fn(&str) -> bool,
    unpreservable: &str,
) -> Result<Vec<u8>> {
    let package = source.package()?;
    let files = package.files()?;
    let omitted: HashSet<_> = files
        .iter()
        .map(String::as_str)
        .filter(|p| remove(p))
        .collect();
    let part = XmlSourcePart::load(source, ODF_MANIFEST)?;
    let raw = part.bytes();
    let xml = raw.strip_prefix(b"\xef\xbb\xbf").unwrap_or(raw);
    let offset = raw.len() - xml.len();
    let mut publication = XmlSplicePublication::new(part.clone());
    for entry in elements(xml, &mut |reader, tag| {
        let (ns, local) = reader.resolver().resolve_element(tag.name());
        Ok(local.as_ref() == b"file-entry"
            && namespace_matches(&ns, MANIFESTNS, reader.decoder(), "ODF manifest")?
            && namespaced_attribute(
                reader,
                tag,
                MANIFESTNS.as_bytes(),
                b"full-path",
                "ODF manifest",
            )?
            .as_deref()
            .is_some_and(remove))
    })? {
        let proof = part.checked_range(offset + entry.start..offset + entry.end, &xml[entry])?;
        publication.replace(proof, AuthoredXmlFragment::deletion())?;
    }
    let (_, out, _) = publication.assemble()?;
    preserve(source, ODF_MANIFEST, out, false, Vec::new(), Some(&omitted))
        .ok_or_else(|| unpreserved(source, unpreservable))
}

/// Replace the content of an existing embedded chart, preserving every
/// other member including the manifest and the host's replacement image.
///
/// # Errors
///
/// Returns an error for an invalid chart, a non-chart member or a package
/// whose other members cannot be preserved exactly.
pub fn replace_chart_content(
    source: &OwnedPackage,
    path: &str,
    xml: &str,
    limits: crate::XmlStreamLimits,
) -> std::result::Result<Vec<u8>, crate::Error> {
    let package = source.package()?;
    let media = path
        .strip_suffix("content.xml")
        .filter(|root| root.ends_with('/'))
        .and_then(|root| package.manifest().get_media_type(root));
    if !matches!(media, Some(ODF_CHART | ODF_CHART_TEMPLATE))
        || xml.len() > MAX_CONTENT_REPLACEMENT_BYTES
    {
        return Err(Error::Unsupported(
            "expected an embedded chart content part within the size limit".into(),
        )
        .into());
    }
    crate::chart::read(xml, limits)?;
    if source.get_file(path)? == xml.as_bytes() {
        return Ok(source.as_bytes().to_vec());
    }
    preserve(
        source,
        path,
        xml.as_bytes().to_vec(),
        true,
        Vec::new(),
        None,
    )
    .ok_or_else(|| {
        unpreserved(
            source,
            "cannot preserve the other members of this chart package",
        )
        .into()
    })
}

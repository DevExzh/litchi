//! Embedded chart subdocuments and their replacement images.
use super::{
    MAX_ADDITION_BYTES, MAX_CONTENT_REPLACEMENT_BYTES, is_signature_owner_path,
    pictures::append_manifest, preserve,
};
use crate::{
    constants::{ODF_CHART, ODF_CHART_TEMPLATE, ODF_MANIFEST},
    core::OwnedPackage,
    namespace::{MANIFESTNS, XLINKNS},
    package::resolve_package_path,
};
use litchi_core::{Error, Result};
use quick_xml::{
    NsReader, XmlVersion,
    events::{BytesStart, Event},
    name::ResolveResult,
};
use soapberry_zip::RegeneratedEntry;
use std::collections::HashSet;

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
    let files = package.files()?;
    let used: HashSet<_> = files
        .iter()
        .map(String::as_str)
        .chain(package.manifest().paths())
        .map(|p| p.split('/').next().unwrap_or_default())
        .collect();
    let mut paths = Vec::new();
    let mut entries = String::new();
    let mut additions = Vec::new();
    let mut serial = 0;
    let mut remaining = MAX_ADDITION_BYTES;
    for &xml in charts {
        remaining = remaining.checked_sub(xml.len()).ok_or_else(|| {
            Error::InvalidFormat("chart additions exceed the package limit".into())
        })?;
        crate::chart::read(xml, limits)?;
        let path = loop {
            serial += 1;
            let name = format!("Object {serial}");
            if !used.contains(name.as_str()) {
                break name;
            }
        };
        for (suffix, media) in [("", ODF_CHART), ("content.xml", "text/xml")] {
            entries.push_str(&format!(r#"<m:file-entry xmlns:m="{MANIFESTNS}" m:full-path="{path}/{suffix}" m:media-type="{media}"/>"#));
        }
        additions.push(RegeneratedEntry::new(
            format!("{path}/content.xml"),
            xml.as_bytes(),
        ));
        paths.push(path);
    }
    Ok((append_manifest(source, entries, additions)?, paths))
}

fn malformed() -> Error {
    Error::InvalidFormat("invalid XML while checking chart dependencies".into())
}

#[inline(never)]
fn attribute(
    reader: &NsReader<&[u8]>,
    tag: &BytesStart<'_>,
    ns: &str,
    key: &[u8],
) -> Result<Option<String>> {
    for attr in tag.attributes() {
        let attr = attr.map_err(|_| malformed())?;
        if attr.key.local_name().as_ref() == key
            && matches!(reader.resolver().resolve_attribute(attr.key).0, ResolveResult::Bound(uri) if uri.as_ref() == ns.as_bytes())
        {
            return Ok(Some(
                attr.decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                    .map_err(|_| malformed())?
                    .into_owned(),
            ));
        }
    }
    Ok(None)
}

/// Drop an unreferenced chart directory and preview after removing the host frame.
///
/// # Errors
/// Returns an error for an invalid object path or an unsafe package edit.
#[cold]
pub fn remove_chart_parts(
    source: &OwnedPackage,
    path: &str,
    preview: Option<&str>,
) -> Result<Vec<u8>> {
    let package = source.package()?;
    let manifest = package.manifest();
    let dir = path
        .strip_suffix("content.xml")
        .filter(|d| d.ends_with('/'))
        .ok_or_else(malformed)?;
    let root = dir.trim_end_matches('/');
    if resolve_package_path(root)? != root
        || !matches!(
            manifest
                .get_media_type(dir)
                .or_else(|| manifest.get_media_type(root)),
            Some(ODF_CHART | ODF_CHART_TEMPLATE)
        )
    {
        return Err(malformed());
    }
    let mut remove_object = true;
    let mut image = preview
        .and_then(|p| resolve_package_path(p).ok())
        .filter(|p| {
            p.starts_with("ObjectReplacements/")
                || (p.starts_with("Pictures/")
                    && manifest
                        .get_media_type(p)
                        .is_some_and(|s| s.starts_with("image/")))
        });
    let files = package.files()?;
    // A preview and its object can be shared independently, even across sheets.
    for part in files
        .iter()
        .filter(|p| p.ends_with(".xml") && !p.starts_with(dir) && !p.starts_with("META-INF/"))
    {
        let xml = package.get_file(part)?;
        let mut reader = NsReader::from_reader(xml.as_slice());
        loop {
            match reader.read_event().map_err(|_| malformed())? {
                Event::Start(tag) | Event::Empty(tag) => {
                    let Some(href) = attribute(&reader, &tag, XLINKNS, b"href")? else {
                        continue;
                    };
                    let href = href.split(['#', '?']).next().unwrap_or_default();
                    let relative = match part.rsplit_once('/') {
                        Some((base, _)) => format!("{base}/{href}"),
                        None => href.to_owned(),
                    };
                    if let Ok(target) = resolve_package_path(&relative) {
                        if target == root || target.starts_with(dir) {
                            remove_object = false;
                        }
                        if image.as_ref() == Some(&target) {
                            image = None;
                        }
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }
    }
    let remove = |p: &str| {
        (remove_object && (p == root || p.starts_with(dir))) || image.as_deref() == Some(p)
    };
    let omitted: HashSet<_> = files
        .iter()
        .map(String::as_str)
        .filter(|p| remove(p))
        .collect();
    if !remove_object && image.is_none() {
        return Ok(source.as_bytes().to_vec());
    }
    let raw = package.get_file(ODF_MANIFEST)?;
    let mut reader = NsReader::from_reader(raw.as_slice());
    let mut out = Vec::new();
    let mut from = 0;
    loop {
        let start = reader.buffer_position() as usize;
        let (ns, event) = reader.read_resolved_event().map_err(|_| malformed())?;
        let full = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag)
                if tag.local_name().as_ref() == b"file-entry"
                    && matches!(ns, ResolveResult::Bound(uri) if uri.as_ref() == MANIFESTNS.as_bytes()) =>
            {
                if attribute(&reader, &tag, MANIFESTNS, b"full-path")?
                    .as_deref()
                    .is_some_and(remove)
                {
                    if full {
                        reader.read_to_end(tag.name()).map_err(|_| malformed())?;
                    }
                    out.extend_from_slice(&raw[from..start]);
                    from = reader.buffer_position() as usize;
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    out.extend_from_slice(&raw[from..]);
    preserve(source, ODF_MANIFEST, out, false, Vec::new(), Some(&omitted)).ok_or_else(|| {
        Error::Unsupported("cannot preserve package members while removing a chart".into())
    })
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
    if !matches!(
        media,
        Some(ODF_CHART | ODF_CHART_TEMPLATE)
    ) || xml.len() > MAX_CONTENT_REPLACEMENT_BYTES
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
        let reason = if package
            .files()
            .is_ok_and(|files| files.iter().any(|p| is_signature_owner_path(p)))
        {
            "editing the chart would invalidate the package signature"
        } else {
            "cannot preserve the other members of this chart package"
        };
        Error::Unsupported(reason.into()).into()
    })
}

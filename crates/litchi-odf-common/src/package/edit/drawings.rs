//! Resource references in removed drawing markup.
use super::{
    charts::{drop_members, elements},
    pictures::subtract_references,
};
use crate::{
    constants::is_odf_mime_type,
    core::OwnedPackage,
    namespace::{ANIMNS, DRAWNS, PRESENTATIONNS, XLINKNS, namespace_matches, namespaced_attribute},
    package::{is_linked_href, resolve_package_path},
};
use litchi_core::Result;
use std::{collections::HashSet, ops::Range};

/// Discard drawing resources whose last use disappeared from `content.xml`.
///
/// `removed` gives sorted, disjoint ranges in the original XML. Only typed
/// links in those ranges nominate members. A retained link anywhere in the
/// edited package, including one into a subdocument, keeps its target.
///
/// # Errors
/// Returns an error if the edited package cannot be opened.
#[cold]
pub fn prune_drawings(
    bytes: Vec<u8>,
    original: &str,
    mut removed: &[Range<usize>],
) -> Result<Vec<u8>> {
    let source = OwnedPackage::from_bytes(bytes)?;
    let package = source.package()?;
    let manifest = package.manifest();
    let mut paths = HashSet::new();
    let offset = usize::from(original.starts_with('\u{feff}')) * 3;
    let scan = elements(&original.as_bytes()[offset..], &mut |reader, tag| {
        let end = offset + reader.buffer_position() as usize;
        while removed.first().is_some_and(|r| end > r.end) {
            removed = &removed[1..];
        }
        if removed.first().is_none_or(|r| end <= r.start) {
            return Ok(false);
        }
        let local = tag.local_name();
        let namespace = match local.as_ref() {
            b"object" | b"object-ole" | b"image" | b"plugin" => DRAWNS,
            b"sound" => PRESENTATIONNS,
            b"audio" => ANIMNS,
            _ => return Ok(false),
        };
        let (ns, _) = reader.resolver().resolve_element(tag.name());
        if !namespace_matches(&ns, namespace, reader.decoder(), "ODF drawing")? {
            return Ok(false);
        }
        let Some(href) =
            namespaced_attribute(reader, tag, XLINKNS.as_bytes(), b"href", "ODF drawing")?
        else {
            return Ok(false);
        };
        if is_linked_href(&href) {
            return Ok(false);
        }
        let Ok(path) = resolve_package_path(&href) else {
            return Ok(false);
        };
        let media = manifest.get_media_type(&path);
        let known = match local.as_ref() {
            b"object" | b"object-ole" => {
                if manifest
                    .get_media_type(&format!("{path}/"))
                    .is_some_and(is_odf_mime_type)
                    && package.has_file(&format!("{path}/content.xml"))
                {
                    paths.insert(format!("{path}/"));
                }
                media == Some("application/vnd.sun.star.oleobject")
            },
            b"image" => media.is_some_and(|ty| {
                (path.starts_with("Pictures/")
                    || path.starts_with("media/")
                    || path.starts_with("ObjectReplacements/"))
                    && (ty.starts_with("image/")
                        || ty.starts_with("application/x-openoffice-gdimetafile")
                        || ty.is_empty() && path.starts_with("ObjectReplacements/"))
            }),
            _ => {
                (path.starts_with("Media/") || path.starts_with("media/"))
                    && media.is_some_and(|ty| ty.starts_with("audio/") || ty.starts_with("video/"))
            },
        };
        if known && package.has_file(&path) {
            paths.insert(path);
        }
        Ok(false)
    });
    if scan.is_ok()
        && !paths.is_empty()
        && !original.contains("xml:base")
        && subtract_references(&package, &mut paths).is_ok()
        && !paths.is_empty()
        && let Ok(output) = drop_members(
            &source,
            &|path| {
                paths.contains(path)
                    || path
                        .match_indices('/')
                        .any(|(i, _)| paths.contains(&path[..=i]))
            },
            "cannot preserve package members while removing drawings",
        )
    {
        return Ok(output);
    }
    drop(package);
    Ok(source.into_inner())
}

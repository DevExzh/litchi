//! Keep untouched ZIP members when a cell or sheet edit only changes content.xml.

use super::{Archive, Result, Splice, XmlSourcePart, publication, splice_part};
use litchi_odf_common::package::{MAX_CONTENT_REPLACEMENT_BYTES, replace_content_xml_spliced};

/// Remove an empty catalog with its last rule only if the wrapper owns
/// nothing else. A comment, extension or other rule belongs to the catalog.
pub(super) fn rule_removal(
    xml: &str,
    spans: &[super::Span],
    rule: usize,
) -> std::ops::Range<usize> {
    let child = &spans[rule];
    if let Some(parent) = child.parent.map(|i| &spans[i])
        && xml[parent.tag_end..child.start].trim_ascii().is_empty()
        && xml[child.end..parent.close_start].trim_ascii().is_empty()
        && super::tag_parts(&xml[parent.start..parent.tag_end])
            .is_ok_and(|(_, attrs, _)| attrs.iter().all(|(k, _)| k.starts_with("xmlns:")))
    {
        return parent.start..parent.end;
    }
    child.start..child.end
}

pub(crate) fn splice_sheet(source: &[u8], mut edits: Vec<Splice>, limit: usize) -> Result<Vec<u8>> {
    super::sort_edits(&mut edits);
    if let Some(bytes) = preserve(source, &edits, limit) {
        return Ok(bytes);
    }
    // The bounded logical writer also supports larger content parts and
    // producer layouts the package preservation path cannot copy.
    splice_part(source, "content.xml", edits, limit)
}

fn preserve(source: &[u8], edits: &[Splice], limit: usize) -> Option<Vec<u8>> {
    let archive = Archive::from_bytes(source.to_vec()).ok()?;
    let part = XmlSourcePart::load(archive.package(), "content.xml").ok()?;
    replace(&archive, &part, edits, limit)
}

fn replace(
    archive: &Archive,
    part: &XmlSourcePart,
    edits: &[Splice],
    limit: usize,
) -> Option<Vec<u8>> {
    let original = part.bytes();
    let len = edits.iter().try_fold(original.len(), |n, (range, text)| {
        n.checked_sub(range.len())?.checked_add(text.len())
    })?;
    if len > MAX_CONTENT_REPLACEMENT_BYTES {
        return None;
    }
    let mut candidate = Vec::with_capacity(len);
    let mut cursor = 0;
    for (range, text) in edits {
        candidate.extend_from_slice(original.get(cursor..range.start)?);
        candidate.extend_from_slice(text);
        cursor = range.end;
    }
    candidate.extend_from_slice(original.get(cursor..)?);
    let publication = publication(part, edits.to_vec()).ok()?;
    let bytes = replace_content_xml_spliced(
        archive.package(),
        std::str::from_utf8(&candidate).ok()?,
        publication,
    )
    .ok()?;
    (bytes.len() <= limit).then_some(bytes)
}

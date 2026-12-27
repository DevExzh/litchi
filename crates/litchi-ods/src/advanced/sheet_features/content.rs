//! Keep untouched ZIP members when a cell or sheet edit only changes content.xml.

use super::{Archive, Result, Splice, XmlSourcePart, publication, splice_part};
use litchi_odf_common::package::{MAX_CONTENT_REPLACEMENT_BYTES, replace_content_xml_spliced};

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
    replace(&archive, &part, edits, limit, None)
}

// A map is optional. Audit its copied fragments through the same publication
// as a worksheet splice, while the original Calc edit is still available.
pub(super) fn project(
    archive: &Archive,
    mut edits: Vec<Splice>,
    limit: usize,
) -> Result<Option<Vec<u8>>> {
    super::sort_edits(&mut edits);
    let part = XmlSourcePart::load(archive.package(), "content.xml")?;
    let Ok(checked) = publication(&part, edits.clone()) else {
        return Ok(None);
    };
    if let Some(bytes) = replace(archive, &part, &edits, limit, Some(checked)) {
        return Ok(Some(bytes));
    }
    splice_part(&archive.shared_bytes_owner(), "content.xml", edits, limit).map(Some)
}

fn replace(
    archive: &Archive,
    part: &XmlSourcePart,
    edits: &[Splice],
    limit: usize,
    checked: Option<super::XmlSplicePublication>,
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
    let publication = checked.or_else(|| publication(part, edits.to_vec()).ok())?;
    let bytes = replace_content_xml_spliced(
        archive.package(),
        std::str::from_utf8(&candidate).ok()?,
        publication,
    )
    .ok()?;
    (bytes.len() <= limit).then_some(bytes)
}

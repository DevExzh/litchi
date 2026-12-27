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

// Compare reordered attributes only when the compact bodies differ.
// Retain the writer's attribute order when emitting a derived style.
pub(super) fn normalized(base: &str, compare: bool) -> Option<String> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_str(base);
    let mut out = String::new();
    loop {
        let start = usize::try_from(reader.buffer_position()).ok()?;
        let event = reader.read_event().ok()?;
        let text = &base[start..usize::try_from(reader.buffer_position()).ok()?];
        match event {
            Event::Start(ref t) | Event::Empty(ref t)
                if compare
                    || matches!(
                        t.name().as_ref(),
                        b"table:table-row"
                            | b"table:table-cell"
                            | b"table:covered-table-cell"
                            | b"table:table-column"
                    ) =>
            {
                let (tag, mut attrs, empty) = super::tag_parts(text).ok()?;
                if compare {
                    let mut ordered = std::collections::BTreeMap::new();
                    for (name, value) in attrs.drain(..) {
                        ordered.insert(name, value);
                    }
                    attrs.extend(ordered);
                }
                out.push_str(&super::render_tag(&tag, &attrs, empty));
            },
            Event::Eof => return Some(out),
            _ => out.push_str(text),
        }
    }
}

// A projected row can include untouched neighbouring cells whose tags
// use spaces around '='. Only retry these copies when the audit fails.
// Keep text, unknown markup and the original attribute order intact.
pub(super) fn project(
    archive: &Archive,
    mut edits: Vec<Splice>,
    limit: usize,
) -> Result<Option<Vec<u8>>> {
    super::sort_edits(&mut edits);
    let part = XmlSourcePart::load(archive.package(), "content.xml")?;
    let checked = match publication(&part, edits.clone()) {
        Ok(checked) => checked,
        Err(_) => {
            for (_, fragment) in &mut edits {
                if fragment.starts_with(b"<table:")
                    && let Ok(xml) = std::str::from_utf8(fragment)
                    && let Some(compact) = normalized(xml, false)
                {
                    *fragment = compact.into_bytes();
                }
            }
            let Ok(checked) = publication(&part, edits.clone()) else {
                return Ok(None);
            };
            checked
        },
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

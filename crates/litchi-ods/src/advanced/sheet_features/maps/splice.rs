//! Only new bytes are authored. Keep source-owned rows, cells and styles
//! out of the compact XML writer, even when duplicating a repeated run.
use super::super::{Archive, Result, Span, invalid_error};
use crate::advanced::lexical_attribute_value_range;
pub(super) use litchi_odf_common::core::AuthoredXmlFragment as Fragment;
use litchi_odf_common::core::{
    XmlSourcePart, XmlSplicePublication, rebuild_package_with_xml_splices,
};
use litchi_odf_common::package::replace_content_xml_spliced;
use std::ops::Range;

pub(super) type Change = (Range<usize>, Fragment);

#[derive(Default)]
pub(super) struct Plan {
    pub(super) part: Option<XmlSourcePart>,
    pub(super) edits: Vec<Change>,
    pub(super) cells: Option<Vec<(super::Rect, usize)>>,
}

impl Plan {
    fn source(&mut self, archive: &Archive) -> Result<&XmlSourcePart> {
        if self.part.is_none() {
            self.part = Some(XmlSourcePart::load(archive.package(), "content.xml")?);
        }
        self.part
            .as_ref()
            .ok_or_else(|| invalid_error("ODS content part unavailable"))
    }

    pub(super) fn copy(
        &mut self,
        archive: &Archive,
        s: &Span,
        changes: &mut [Change],
    ) -> Result<Fragment> {
        Fragment::copy_with_edits(self.source(archive)?, s.start..s.end, changes)
    }

    pub(super) fn publish(mut self, archive: &Archive, limit: usize) -> Result<Option<Vec<u8>>> {
        if self.edits.is_empty() {
            return Ok(None);
        }
        let part = self.source(archive)?.clone();
        self.edits.sort_by_key(|(r, _)| (r.start, r.end));
        let mut candidate = Vec::new();
        let mut cursor = 0;
        for (range, fragment) in &self.edits {
            candidate.extend_from_slice(
                part.bytes()
                    .get(cursor..range.start)
                    .ok_or_else(|| invalid_error("ODS conditional format splices overlap"))?,
            );
            candidate.extend_from_slice(fragment.bytes());
            cursor = range.end;
        }
        candidate.extend_from_slice(
            part.bytes()
                .get(cursor..)
                .ok_or_else(|| invalid_error("invalid ODS projection end"))?,
        );
        let xml = std::str::from_utf8(&candidate)
            .map_err(|_| invalid_error("invalid ODS projection XML"))?;
        let publication = || {
            let mut publication = XmlSplicePublication::new(part.clone());
            for (range, fragment) in &self.edits {
                let expected = part
                    .bytes()
                    .get(range.clone())
                    .ok_or_else(|| invalid_error("invalid ODS projection span"))?;
                publication.replace(
                    part.checked_range(range.clone(), expected)?,
                    fragment.clone(),
                )?;
            }
            Ok::<_, litchi_core::Error>(publication)
        };
        if let Ok(bytes) = replace_content_xml_spliced(archive.package(), xml, publication()?)
            && bytes.len() <= limit
        {
            return Ok(Some(bytes));
        }
        rebuild_package_with_xml_splices(archive.package(), vec![publication()?], limit).map(Some)
    }
}

// Only the attribute payload changes. Inserting and removing a direct
// assignment also inserts and removes its one separator.
pub(super) fn assignment(
    xml: &str,
    s: &Span,
    key: &str,
    present: bool,
    name: &str,
) -> Result<Change> {
    let encoded = super::super::escape_xml(name)
        .replace('\n', "&#10;")
        .replace('\t', "&#9;")
        .replace('\r', "&#13;");
    if present {
        let value = lexical_attribute_value_range(xml, s.start..s.tag_end, key.as_bytes())?;
        if name.is_empty() {
            let start = xml[s.start..value.start]
                .rfind(key)
                .ok_or_else(|| invalid_error(format!("missing ODS {key}")))?
                + s.start;
            return Ok((start - 1..value.end + 1, Fragment::deletion()));
        }
        Ok((value, Fragment::text(encoded)?))
    } else {
        let at = s.tag_end
            - if xml[s.start..s.tag_end].ends_with("/>") {
                2
            } else {
                1
            };
        Ok((at..at, Fragment::text(format!(" {key}=\"{encoded}\""))?))
    }
}

pub(super) fn children(xml: &str, s: &Span, mut body: Fragment, close: &str) -> Result<Change> {
    if xml[s.start..s.tag_end].ends_with("/>") {
        body.append(Fragment::end_tag(close)?);
        Ok((
            s.tag_end - 2..s.tag_end,
            Fragment::text(">")?.followed_by(body),
        ))
    } else {
        Ok((s.close_start..s.close_start, body))
    }
}

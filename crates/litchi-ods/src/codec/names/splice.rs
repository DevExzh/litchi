//! Changes to `content.xml` that leave every other byte as it is.

use std::ops::Range;

use litchi_core::Result;
use litchi_odf_common::core::{
    AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication, rebuild_package_with_xml_splices,
};

use super::{MAX_CONTENT_BYTES, invalid, invalid_error};
use crate::package::Archive;

/// One change to the text of `content.xml`.
#[derive(Debug)]
pub(crate) struct Edit {
    pub(super) range: Range<usize>,
    pub(super) content: Content,
}

/// What stands in the range of an [`Edit`] afterwards.
#[derive(Debug)]
pub(super) enum Content {
    Nothing,
    /// New elements.
    Markup(String),
    /// The empty element of the range with a child.
    Expanded(String),
    /// The elements of another range.
    Moved(Range<usize>),
}

impl Edit {
    /// Put an edit in its place among `edits`, behind one of the same range.
    #[inline(never)]
    pub(super) fn put(edits: &mut Vec<Self>, range: Range<usize>, content: Content) {
        let place = (range.start, range.end);
        let at = edits.partition_point(|edit| (edit.range.start, edit.range.end) <= place);
        edits.insert(at, Self { range, content });
    }

    fn text<'a>(&'a self, xml: &'a str) -> Option<&'a str> {
        match &self.content {
            Content::Nothing => Some(""),
            Content::Markup(text) | Content::Expanded(text) => Some(text),
            Content::Moved(from) => xml.get(from.clone()),
        }
    }
}

/// The text after `edits`.
#[inline(never)]
pub(super) fn apply(xml: &str, edits: &[Edit]) -> Result<String> {
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    for edit in edits {
        let (Some(before), Some(text)) = (xml.get(cursor..edit.range.start), edit.text(xml)) else {
            return invalid("overlapping named-definition XML spans");
        };
        output.push_str(before);
        output.push_str(text);
        cursor = edit.range.end;
    }
    let rest = xml
        .get(cursor..)
        .ok_or_else(|| invalid_error("named-definition XML span is invalid"))?;
    output.push_str(rest);
    if output.len() > MAX_CONTENT_BYTES {
        return invalid("updated ODS content.xml exceeds the mutation limit");
    }
    Ok(output)
}

/// The package after `edits`. The rest of `content.xml` can have any layout.
pub(crate) fn publish(package: &Archive, edits: &[Edit]) -> Result<Archive> {
    let target = apply(package.content_xml(), edits)?;
    let part = XmlSourcePart::load(package.package(), "content.xml")?;
    package
        .replace_spliced_content_xml(&target, publication(&part, edits)?)
        .or_else(|_| {
            // This writer takes archives whose members cannot be copied.
            let publications = vec![publication(&part, edits)?];
            let bytes =
                rebuild_package_with_xml_splices(package.package(), publications, usize::MAX)?;
            Archive::from_bytes_with_xml_limits(bytes, package.xml_limits_value())
        })
}

#[inline(never)]
fn publication(part: &XmlSourcePart, edits: &[Edit]) -> Result<XmlSplicePublication> {
    let mut publication = XmlSplicePublication::new(part.clone());
    let mut edits = edits.iter().peekable();
    while let Some(Edit { range, content }) = edits.next() {
        let expected = part.bytes().get(range.clone()).unwrap_or_default();
        let proof = part.checked_range(range.clone(), expected)?;
        let fragment = match content {
            Content::Nothing => AuthoredXmlFragment::deletion(),
            Content::Markup(text) => AuthoredXmlFragment::markup(text.as_bytes())?,
            Content::Expanded(text) => {
                publication.expand_empty(proof, text.clone().into_bytes())?;
                continue;
            },
            Content::Moved(from) => {
                let mut moved = AuthoredXmlFragment::relocated(part, from.clone())?;
                // Several elements can go to one place.
                while let Some(next) = edits.next_if(|next| next.range == *range) {
                    if let Content::Moved(from) = &next.content {
                        let next = AuthoredXmlFragment::relocated(part, from.clone())?;
                        moved = moved.followed_by(next);
                    }
                }
                moved
            },
        };
        publication.replace(proof, fragment)?;
    }
    Ok(publication)
}

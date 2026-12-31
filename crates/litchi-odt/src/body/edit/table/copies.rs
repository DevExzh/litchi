//! Source-owned table fragments may contain indentation and significant spaces.
//! Retain their proofs through comment repair and the final splice sort.
use super::super::{
    AuthoredXmlFragment as Fragment, Node, Result, Splice, XmlSourcePart, classify, start_tag_range,
};
use std::ops::Range;

#[derive(Default)]
pub(in crate::body::edit) struct Copies {
    part: Option<XmlSourcePart>,
    fragments: Vec<(Range<usize>, Fragment)>,
}

impl Copies {
    pub(in crate::body::edit) fn new(part: XmlSourcePart) -> Self {
        Self {
            part: Some(part),
            fragments: Vec::new(),
        }
    }
    pub(super) fn copy(
        &self,
        source: Node<'_>,
        edits: &mut [(Range<usize>, Fragment)],
    ) -> Result<Fragment> {
        let part = self
            .part
            .as_ref()
            .expect("table publication has a checked source");
        if edits.is_empty() {
            Fragment::relocated(part, source.range())
        } else {
            Fragment::copy_with_edits(part, source.range(), edits)
        }
    }
    pub(super) fn cell(&self, source: Node<'_>, tag: String) -> Result<Fragment> {
        if tag == source.start_tag() {
            self.copy(source, &mut [])
        } else if source.is_empty_element() {
            Fragment::markup(tag.into_bytes())
        } else {
            self.copy(
                source,
                &mut [(
                    start_tag_range(source),
                    Fragment::start_tag(tag.into_bytes())?,
                )],
            )
        }
    }
    pub(super) fn record(&mut self, at: Range<usize>, fragment: Fragment) -> Result<String> {
        let bytes = std::str::from_utf8(fragment.bytes())
            .map_err(|_| super::rows::grid_error())?
            .to_owned();
        self.fragments.push((at, fragment));
        Ok(bytes)
    }
    pub(in crate::body::edit) fn source(&mut self) -> Option<XmlSourcePart> {
        self.fragments
            .sort_unstable_by_key(|(at, _)| std::cmp::Reverse((at.start, at.end)));
        self.part.take()
    }
    pub(in crate::body::edit) fn fragment(&mut self, splice: Splice) -> Result<Fragment> {
        while self
            .fragments
            .last()
            .is_some_and(|(at, _)| (at.start, at.end) <= (splice.range.start, splice.range.end))
        {
            let (at, source) = self.fragments.pop().expect("checked source");
            if at == splice.range && source.bytes() == splice.bytes.as_bytes() {
                return Ok(source);
            }
        }
        classify(splice.bytes, splice.start_tag)
    }
}

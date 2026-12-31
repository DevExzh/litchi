//! Source-owned table fragments may contain indentation and significant spaces.
//! Retain their proofs through comment repair and the final splice sort.
use super::super::{
    AuthoredXmlFragment as Fragment, Node, Result, Splice, XmlSourcePart, classify, start_tag_range,
};
use std::ops::Range;

#[derive(Default)]
pub(in crate::body::edit) struct Copies {
    part: Option<XmlSourcePart>,
    positions: Vec<(usize, usize)>,
    fragments: Vec<Fragment>,
}

impl Copies {
    pub(in crate::body::edit) fn new(part: XmlSourcePart) -> Self {
        Self {
            part: Some(part),
            ..Self::default()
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
        self.positions.push((position(&at), self.fragments.len()));
        self.fragments.push(fragment);
        Ok(bytes)
    }
    pub(in crate::body::edit) fn source(&mut self) -> Option<XmlSourcePart> {
        self.positions.sort_unstable();
        self.positions.reverse();
        self.part.take()
    }
    pub(in crate::body::edit) fn fragment(&mut self, splice: Splice) -> Result<Fragment> {
        let key = position(&splice.range);
        while let Some(&(pos, i)) = self.positions.last() {
            if pos > key {
                break;
            }
            self.positions.pop();
            let source = &mut self.fragments[i];
            if pos == key && source.bytes() == splice.bytes.as_bytes() {
                return Ok(std::mem::replace(source, Fragment::deletion()));
            }
        }
        classify(splice.bytes, splice.start_tag)
    }
}

// A non-overlapping publication permits an insertion and a replacement
// at the same byte. The low bit puts the insertion first.
fn position(range: &Range<usize>) -> usize {
    range.start * 2 + usize::from(!range.is_empty())
}

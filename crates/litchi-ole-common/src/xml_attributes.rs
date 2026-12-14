//! Bounded attribute iteration for legacy Office readers.
//!
//! The OLE and OPC extension traits and iterators have distinct public
//! identities so a downstream crate can implement traits for both.

use quick_xml::events::BytesStart;
use quick_xml::events::attributes::{AttrError, Attribute, Attributes};
use xml_minifier::xml_attributes as shared;

/// Bounded attribute iteration for quick-xml start tags.
pub trait BytesStartExt {
    /// Yield attributes up to and including the first error, preserving
    /// quick-xml's error positions and duplicate-name precedence.
    fn checked_attributes(&self) -> CheckedAttributes<'_>;

    /// Yield all occurrences, including repeated names, without duplicate
    /// checking. Lexical errors and recovery follow quick-xml.
    fn unchecked_attributes(&self) -> Attributes<'_>;
}

impl BytesStartExt for BytesStart<'_> {
    #[inline]
    fn checked_attributes(&self) -> CheckedAttributes<'_> {
        CheckedAttributes {
            inner: shared::BytesStartExt::checked_attributes(self),
        }
    }

    #[inline]
    fn unchecked_attributes(&self) -> Attributes<'_> {
        shared::BytesStartExt::unchecked_attributes(self)
    }
}

/// The iterator returned by [`BytesStartExt::checked_attributes`].
#[derive(Clone, Debug)]
pub struct CheckedAttributes<'a> {
    inner: shared::CheckedAttributes<'a>,
}

impl<'a> Iterator for CheckedAttributes<'a> {
    type Item = Result<Attribute<'a>, AttrError>;

    #[inline]
    fn next(&mut self) -> Option<Self::Item> {
        self.inner.next()
    }
}

impl core::iter::FusedIterator for CheckedAttributes<'_> {}

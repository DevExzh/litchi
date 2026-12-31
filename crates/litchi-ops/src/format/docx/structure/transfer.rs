//! Reading the source of a structural transfer. Copying, reserving IDs
//! and locating ranges share the checked XML reader and its error mapping.
use super::super::{DocxEditor, element};
use crate::Result;
use litchi_docx::document::Snapshot;
use litchi_ooxml_common::xml::attributes::CheckedAttributes;
use quick_xml::{
    NsReader,
    events::{Event, attributes::Attribute},
};
use std::borrow::Cow;

impl DocxEditor {
    /// Both endpoints of a transfer are resolved against the same main XML.
    #[inline(never)]
    pub(super) fn transfer_source(&self) -> Result<Snapshot> {
        Ok(match self {
            Self::Source(edit) => edit.source()?,
            Self::Edit(edit) => edit.source()?,
            Self::Unsigned(package) => package.edit()?.source()?,
        })
    }
}

#[inline(never)]
pub(super) fn event<'a>(reader: &mut NsReader<&'a [u8]>) -> Result<Event<'a>> {
    reader
        .read_event()
        .map_err(|e| litchi_docx::Error::from(e).into())
}

#[inline(never)]
pub(super) fn attribute<'a>(attrs: &mut CheckedAttributes<'a>) -> Result<Option<Attribute<'a>>> {
    attrs
        .next()
        .transpose()
        .map_err(|e| litchi_docx::Error::Xml(e.to_string()).into())
}

#[inline(never)]
pub(super) fn value<'a>(a: &'a Attribute<'_>, reader: &NsReader<&[u8]>) -> Result<Cow<'a, str>> {
    a.decoded_and_normalized_value(quick_xml::XmlVersion::Explicit1_0, reader.decoder())
        .map_err(|e| litchi_docx::Error::from(e).into())
}

#[cold]
pub(super) fn refusal(message: &'static str) -> crate::Error {
    element::refusal(message)
}

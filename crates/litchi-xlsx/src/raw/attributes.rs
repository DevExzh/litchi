//! One lexical pass over frequently queried SpreadsheetML start tags.

use std::borrow::Cow;

use litchi_ooxml_common::xml::{attributes::BytesStartExt as _, unqualified_attribute_value};
use quick_xml::{encoding::Decoder, events::BytesStart};
use smallvec::SmallVec;

use crate::Result;
use crate::error::invalid;

type Fields<'a> = SmallVec<[(&'a [u8], &'a str); 12]>;

pub(super) struct Attributes<'a, 'xml> {
    element: &'a BytesStart<'xml>,
    decoder: Decoder,
    plain: Option<Fields<'a>>,
}

impl<'a, 'xml> Attributes<'a, 'xml> {
    pub(super) fn new(element: &'a BytesStart<'xml>, decoder: Decoder) -> Self {
        Self {
            element,
            decoder,
            plain: plain_fields(element, decoder),
        }
    }

    pub(super) fn get(&self, key: &[u8]) -> Result<Option<Cow<'a, str>>> {
        if let Some(fields) = &self.plain {
            return Ok(fields
                .iter()
                .find(|(name, _)| *name == key)
                .map(|(_, value)| Cow::Borrowed(*value)));
        }
        Ok(unqualified_attribute_value(self.element, key, self.decoder)?.map(Cow::Owned))
    }

    pub(super) fn string(&self, key: &[u8]) -> Result<Option<String>> {
        Ok(self.get(key)?.map(Cow::into_owned))
    }

    pub(super) fn parsed<T: std::str::FromStr>(
        &self,
        key: &[u8],
        field: &str,
    ) -> Result<Option<T>> {
        self.get(key)?
            .map(|value| {
                value
                    .parse()
                    .map_err(|_| invalid(format!("invalid {field} '{value}'")))
            })
            .transpose()
    }

    pub(super) fn boolean(&self, key: &[u8], field: &str) -> Result<Option<bool>> {
        self.get(key)?
            .map(|value| match value.as_ref() {
                "0" | "false" => Ok(false),
                "1" | "true" => Ok(true),
                _ => Err(invalid(format!("invalid {field} '{value}'"))),
            })
            .transpose()
    }
}

fn plain_fields<'a>(element: &'a BytesStart<'_>, decoder: Decoder) -> Option<Fields<'a>> {
    let mut fields = Fields::new();
    for attribute in element.checked_attributes() {
        let attribute = attribute.ok()?;
        let Cow::Borrowed(raw) = attribute.value else {
            return None;
        };
        // These literal ASCII bytes have the same value in all supported
        // ASCII-compatible XML encodings and need no XML normalization.
        if fields.len() == fields.inline_size()
            || !raw
                .iter()
                .all(|&b| (b' '..=b'~').contains(&b) && !matches!(b, b'&' | b'<'))
        {
            return None;
        }
        let Cow::Borrowed(value) = decoder.decode(raw).ok()? else {
            return None;
        };
        fields.push((attribute.key.into_inner(), value));
    }
    Some(fields)
}

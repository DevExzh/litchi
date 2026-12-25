//! Typefaces that text edits add to the font list of the live document.

use super::{Error, Refusal, Result, Transaction, blank, records::Replacement};
use crate::{RecordType, record_wire as wire};

/// The most fonts that a presentation can list.
const MAX_FONTS: usize = 129;

/// The UTF-16 units of the name of a font, with its terminator.
const NAME_UNITS: usize = 32;

impl Transaction {
    /// The position of the typeface `name` in the font list, at the end of
    /// which it is added if the presentation does not have it.
    pub(crate) fn add_font(&mut self, name: &str) -> Result<u16> {
        let refuse = |reason| {
            Error::Refused(Refusal::InvalidElementValue {
                element: "font",
                reason,
            })
        };
        if name.is_empty()
            || name.encode_utf16().count() >= NAME_UNITS
            || name.contains(char::is_control)
        {
            return Err(refuse("a typeface name has 1 to 31 characters"));
        }
        let fonts = self
            .working_presentation()?
            .base_fonts()?
            .ok_or_else(|| refuse("the presentation has no font list"))?
            .fonts;
        let present = fonts
            .iter()
            .position(|font| font.name.eq_ignore_ascii_case(name));
        let index = present.unwrap_or(fonts.len());
        if index >= MAX_FONTS {
            return Err(refuse("the font list is full"));
        }
        // In range by the check above.
        let ordinal = index as u16;
        if present.is_some() {
            return Ok(ordinal);
        }
        // The default character set and family let the system choose them by
        // the name.
        let mut entity = [0; 2 * NAME_UNITS + 4];
        for (slot, unit) in entity.chunks_exact_mut(2).zip(name.encode_utf16()) {
            slot.copy_from_slice(&unit.to_le_bytes());
        }
        entity[2 * NAME_UNITS] = 1;
        entity[2 * NAME_UNITS + 2] = 4;
        let atom = wire::encode(RecordType::FontEntityAtom.as_u16(), 0, ordinal, &entity)?;
        let path = [
            RecordType::Environment.as_u16(),
            RecordType::FontCollection.as_u16(),
        ];
        self.stage_records(None, true, |view| {
            let document = view.document.ok_or_else(super::elements::missing_record)?;
            let list =
                blank::find_nested(document, &path)?.ok_or_else(super::elements::missing_record)?;
            let list = [wire::payload(list)?, &atom].concat();
            Ok(Replacement {
                slide: None,
                document: Some(blank::replace_nested(document, &path, &list)?),
            })
        })?;
        Ok(ordinal)
    }
}

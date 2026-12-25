//! Typefaces that text edits add to the font list of the live document.

use super::{Error, Refusal, Result, Transaction, blank, records::Replacement};
use crate::{RecordType, record_wire as wire};

/// The most fonts that a presentation can list.
const MAX_FONTS: usize = 129;

/// The UTF-16 units of the name of a font, with its terminator.
const NAME_UNITS: usize = 32;

impl Transaction {
    /// The positions of typefaces in the font list, at the end of which those
    /// are added that the presentation does not have.
    pub(crate) fn add_fonts(&mut self, names: &[&str]) -> Result<Vec<u16>> {
        let refuse = |reason| {
            Error::Refused(Refusal::InvalidElementValue {
                element: "font",
                reason,
            })
        };
        let base = self.working_presentation()?.base_fonts()?;
        let base = base.ok_or_else(|| refuse("the presentation has no font list"))?;
        let mut listed: Vec<&str> = base.fonts.iter().map(|font| &*font.name).collect();
        let mut positions = Vec::with_capacity(names.len());
        let mut atoms = Vec::new();
        for &name in names {
            let present = listed
                .iter()
                .position(|other| other.eq_ignore_ascii_case(name));
            let index = present.unwrap_or(listed.len());
            let ordinal =
                u16::try_from(index).map_err(|_error| refuse("the font list is too long"))?;
            positions.push(ordinal);
            if present.is_some() {
                continue;
            }
            if name.is_empty()
                || name.encode_utf16().count() >= NAME_UNITS
                || name.contains(char::is_control)
            {
                return Err(refuse("a typeface name has 1 to 31 characters"));
            }
            if index >= MAX_FONTS {
                return Err(refuse("the font list is full"));
            }
            listed.push(name);
            // The default character set and family let the system choose
            // them by the name.
            let mut entity = [0; 2 * NAME_UNITS + 4];
            for (slot, unit) in entity.chunks_exact_mut(2).zip(name.encode_utf16()) {
                slot.copy_from_slice(&unit.to_le_bytes());
            }
            entity[2 * NAME_UNITS] = 1;
            entity[2 * NAME_UNITS + 2] = 4;
            let kind = RecordType::FontEntityAtom.as_u16();
            atoms.extend(wire::encode(kind, 0, ordinal, &entity)?);
        }
        if atoms.is_empty() {
            return Ok(positions);
        }
        let path = [
            RecordType::Environment.as_u16(),
            RecordType::FontCollection.as_u16(),
        ];
        self.stage_records(None, true, |view| {
            let document = view.document.ok_or_else(super::elements::missing_record)?;
            let list =
                blank::find_nested(document, &path)?.ok_or_else(super::elements::missing_record)?;
            let list = [wire::payload(list)?, &atoms].concat();
            Ok(Replacement {
                slide: None,
                document: Some(blank::replace_nested(document, &path, &list)?),
            })
        })?;
        Ok(positions)
    }
}

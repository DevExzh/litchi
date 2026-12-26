//! Formatting stored in a definition, such as a style or a list level,
//! instead of in the text that uses it.

use super::{CharacterValue, Edit, Error, Refusal, Result};
use crate::parts::fonts::{FIB_INDEX, FontTable, MAX_FONTS};
use crate::parts::styles::modifiers;
use crate::writer::font_table::FontDefinition;

const INVALID: Error = Error::Refused(Refusal::InvalidProperty);

// Compare all compatibility operands as well as the current one. Word
// often writes only one of the pair. A relative toggle must become
// absolute when the caller also changes its baseline.
pub(super) fn replace(
    group: &mut Vec<u8>,
    ops: &[u16],
    fragment: &[u8],
    baseline: Option<bool>,
) -> Result<()> {
    let incoming = modifiers(fragment).ok_or(INVALID)?;
    let existing = modifiers(group).ok_or(INVALID)?;
    let mut found = false;
    let mut same = true;
    for s in existing.iter().filter(|s| ops.contains(&s.opcode)) {
        let value = s.operand_bytes();
        found = true;
        same &= incoming.iter().any(|n| {
            n.opcode == s.opcode
                && (n.operand_bytes() == value
                    || baseline.is_some_and(|base| match value {
                        [0x80] => n.operand_byte() == Some(u8::from(base)),
                        [0x81] => n.operand_byte() == Some(u8::from(!base)),
                        _ => false,
                    }))
        });
    }
    if ops
        == [
            crate::sprm_operations::SPRM_C_RG_FTC0,
            crate::sprm_operations::SPRM_C_RG_FTC2,
        ]
    {
        same &= ops
            .iter()
            .all(|op| existing.iter().any(|s| s.opcode == *op));
    }
    if found && same {
        return Ok(());
    }
    let mut output = super::properties::grpprl_without(group, ops)?;
    // Insert in Word's property order without sorting or rewriting
    // unrelated operands, including unknown ones.
    for item in incoming.iter() {
        let pos = modifiers(&output)
            .ok_or(INVALID)?
            .iter()
            .find(|s| s.opcode & 0x1ff > item.opcode & 0x1ff)
            .map_or(output.len(), |s| s.offset);
        let tail = output.split_off(pos);
        output.extend_from_slice(&fragment[item.offset..item.offset + item.size]);
        output.extend_from_slice(&tail);
    }
    *group = output;
    Ok(())
}

/// The names of the font table, then those of new fonts. Only fonts that a
/// staged definition needs are published.
pub(super) struct Fonts {
    names: Vec<String>,
    stored: usize,
    needed: usize,
}

impl Fonts {
    pub(super) fn new(edit: &Edit) -> Result<Self> {
        let mut names = Vec::new();
        if let Some(bytes) = edit.editor.table_slice(FIB_INDEX).map_err(Error::Invalid)? {
            for font in FontTable::parse(bytes).map_err(Error::Invalid)?.iter() {
                names.push(font.name().to_owned());
            }
        }
        Ok(Self {
            stored: names.len(),
            needed: names.len(),
            names,
        })
    }

    /// The table of a new document, whose fonts have no names here.
    pub(super) fn detached() -> Self {
        Self {
            names: vec![String::new()],
            stored: 1,
            needed: 1,
        }
    }

    /// Register a font for use by a later formatting operand.
    pub(super) fn register(&mut self, name: &str) -> Result<bool> {
        if self.names.iter().any(|font| font == name) {
            return Ok(false);
        }
        if self.stored == 0 {
            return Err(Error::Refused(Refusal::FontNotFound));
        }
        if self.names.len() >= MAX_FONTS || FontDefinition::plain(name).encode().is_none() {
            return Err(INVALID);
        }
        self.names.push(name.to_owned());
        Ok(true)
    }

    /// Whether publication adds to the font table.
    pub(super) fn pending(&self) -> bool {
        self.names.len() > self.stored
    }

    /// Mark the fonts registered so far as needed.
    pub(super) fn keep(&mut self) {
        self.needed = self.names.len();
    }

    pub(super) fn discard_pending(&mut self) {
        self.names.truncate(self.needed);
    }

    pub(super) fn named(&self, index: u16) -> bool {
        self.names
            .get(usize::from(index))
            .is_some_and(|s| !s.trim().is_empty())
    }

    pub(super) fn font_index(&self, name: &str, current: Option<u16>) -> Result<u16> {
        current
            .filter(|&i| self.names.get(usize::from(i)).is_some_and(|s| s == name))
            .or_else(|| {
                self.names
                    .iter()
                    .position(|s| s == name)
                    .and_then(|n| u16::try_from(n).ok())
            })
            .ok_or(Error::Refused(Refusal::FontNotFound))
    }

    /// The modifiers that store `value`, or none where `group` shows the
    /// same color in another stored form.
    pub(super) fn fragment(
        &self,
        group: &[u8],
        value: CharacterValue<'_>,
    ) -> Result<Option<Vec<u8>>> {
        // Word pairs the RGB value with its nearest palette entry, and
        // older files hold only the entry. Keep either form.
        if let CharacterValue::Color(Some(rgb)) = value
            && crate::parts::chp::CharacterProperties::from_sprm(group)
                .is_ok_and(|current| current.color == Some(rgb.into()))
        {
            return Ok(None);
        }
        let mut fragment = if let CharacterValue::Font(name)
        | CharacterValue::ScriptFont(_, name)
        | CharacterValue::HighAnsiFont(name) = value
        {
            let first = (self.names.iter().position(|font| font == name))
                .and_then(|index| u16::try_from(index).ok())
                .ok_or(Error::Refused(Refusal::FontNotFound))?;
            let current = modifiers(group).ok_or(INVALID)?;
            let mut fragment = Vec::new();
            for op in value.property().opcodes() {
                // Several entries can have the same name.
                let ftc = (current.iter().find(|s| s.opcode == *op))
                    .and_then(|s| s.operand_word())
                    .filter(|&i| self.names.get(usize::from(i)).is_some_and(|f| f == name))
                    .unwrap_or(first);
                fragment.extend_from_slice(&op.to_le_bytes());
                fragment.extend_from_slice(&ftc.to_le_bytes());
            }
            fragment
        } else {
            super::character::plain_fragment(value)?
        };
        if matches!(value, CharacterValue::Color(_)) {
            let [lo, hi] = crate::sprm_operations::SPRM_C_ICO.to_le_bytes();
            if !fragment.starts_with(&[lo, hi]) {
                let mut paired = vec![lo, hi, 0];
                paired.extend_from_slice(&fragment);
                fragment = paired;
            }
        }
        crate::parts::styles::validate_character_style_sprms(&fragment, false)
            .map_err(Error::Invalid)?;
        Ok(Some(fragment))
    }

    pub(super) fn publish(&self, edit: &mut Edit) -> Result<()> {
        let fonts = (self.names[self.stored..self.needed].iter())
            .map(String::as_str)
            .collect::<Vec<_>>();
        edit.register_fonts(&fonts, &mut 0)?;
        Ok(())
    }
}

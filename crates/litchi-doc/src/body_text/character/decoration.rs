//! Convert the reader's character decorations into editable Word operands.
use super::{Border, CharacterValue, ScriptFont, Shading};
use crate::parts::chp::{
    CharacterBorder, CharacterBorderStyle, CharacterColor, CharacterShading,
    CharacterShadingPattern,
};
use crate::parts::pap::{ParagraphProperties, ShadingPattern};
use crate::sprm::Grpprl;

fn rgb(color: CharacterColor) -> Option<(u8, u8, u8)> {
    match color {
        CharacterColor::Rgb(r, g, b) => Some((r, g, b)),
        _ => None,
    }
}

impl CharacterBorder {
    /// Return the corresponding editable border for a known Word line style.
    #[must_use]
    pub fn line(self) -> Option<Border> {
        let code = (1..=27).find(|&code| CharacterBorderStyle::from(code) == self.style)?;
        Some(Border {
            style: ParagraphProperties::parse_border_style(code, true).ok()??,
            width: self.width,
            color: rgb(self.color),
            spacing: self.spacing,
            shadow: self.has_shadow,
            frame: self.has_frame,
        })
    }
}

impl CharacterShading {
    /// Return the editable shading when both versions of Word can store its pattern.
    #[must_use]
    pub fn shading(self) -> Option<Shading> {
        let code =
            (0u8..64).find(|&n| CharacterShadingPattern::from(u16::from(n)) == self.pattern)?;
        Some(Shading {
            pattern: ShadingPattern::from_u8(code)?,
            foreground_color: rgb(self.foreground_color),
            background_color: rgb(self.background_color),
        })
    }
}

impl CharacterValue<'_> {
    /// Whether older readers see the same language, border geometry or pattern.
    /// Word chooses its own palette approximations for full RGB values.
    #[must_use]
    pub fn compatible(self, doc: &crate::Document, run: &crate::Run) -> bool {
        let [legacy, current] = self.property().opcodes() else {
            return true;
        };
        for (_, bytes) in doc.character_groups(run) {
            let Ok(group) = Grpprl::parse(bytes) else {
                return false;
            };
            let mut old = None;
            let mut full = None;
            for record in group.iter() {
                if record.opcode == *legacy {
                    old = Some(record.operand_bytes());
                }
                if record.opcode == *current {
                    full = Some(record.operand_bytes());
                }
            }
            if let (Some(a), Some(b)) = (old, full) {
                let agrees = match self {
                    Self::Language(ScriptFont::Latin | ScriptFont::EastAsian, _) => {
                        a == b || (a == [0, 4] && run.properties().is_no_proof == Some(true))
                    },
                    Self::Shading(_) => a[1] >> 2 == b.get(8).copied().unwrap_or_default(),
                    // Brc80 zeros the unused width of a cleared border.
                    // Brc can retain a width even when its line type is zero.
                    Self::Border(_) if a[1] == 0 => b.get(5) == Some(&0),
                    Self::Border(_) => Some(&a[..2]) == b.get(4..6),
                    _ => true,
                };
                if !agrees {
                    return false;
                }
            }
        }
        true
    }
}

//! Formatting of list levels: the label's alignment, following character and
//! character properties, and the indents and tabs of the level's paragraphs.

use super::core::{CharacterFormatting, ParagraphFormatting, WriteError};
use super::numbering::{ListLevel, ListStructure, NumberFormat, level_text};
use crate::parts::numbering::{ListAlignment, ListFollowCharacter, ListLevelMetadata};

/// The formatting of one list level (`LVL`).
#[derive(Debug, Clone)]
pub struct ListLevelFormatting {
    /// Alignment of the number at the first-line indent.
    pub alignment: ListAlignment,
    /// The character after the number.
    pub follow_character: ListFollowCharacter,
    /// Show the numbers of higher levels in Arabic digits.
    pub legal_numbering: bool,
    /// The level whose numbers restart this one, or `Some(0)` for a level
    /// that never restarts. `None` restarts after any higher level.
    pub restart_limit: Option<u8>,
    /// Paragraph properties of the level; Word uses its indents and tabs.
    pub paragraph: ParagraphFormatting,
    /// Character properties of the number or bullet.
    pub number: CharacterFormatting,
}

impl Default for ListLevelFormatting {
    fn default() -> Self {
        Self {
            alignment: ListAlignment::Left,
            follow_character: ListFollowCharacter::Tab,
            legal_numbering: false,
            restart_limit: None,
            paragraph: ParagraphFormatting::default(),
            number: CharacterFormatting::default(),
        }
    }
}

/// The `LVL` of level `number` of `list`, with a bullet's own character.
pub(super) fn encode_level(
    list: &ListStructure,
    formatting: &[ListLevelFormatting],
    number: usize,
    properties: &mut dyn FnMut(&ListLevelFormatting) -> Result<(Vec<u8>, Vec<u8>), WriteError>,
) -> Result<Vec<u8>, WriteError> {
    let missing;
    let level = match list.levels.get(number) {
        Some(level) => level,
        None => {
            let mut level = ListLevel::new(1, NumberFormat::Decimal);
            level.number_text = format!("%{}.", number + 1);
            missing = level;
            &missing
        },
    };
    let Some(formatting) = formatting.get(number) else {
        return level.to_bytes();
    };
    let (paragraph_properties, number_properties) = properties(formatting)?;
    let label_start = 28 + paragraph_properties.len() + number_properties.len();
    let (text, placeholder_positions) = level_text(&level.number_text);
    let bullet = level.number_format == NumberFormat::Bullet;
    let mut bytes = level.to_bytes_with_metadata(Some(&ListLevelMetadata {
        legal_numbering: formatting.legal_numbering,
        no_restart: formatting.restart_limit.is_some(),
        restart_limit: formatting.restart_limit,
        follow_character: formatting.follow_character,
        placeholder_positions: if bullet {
            [0; 9]
        } else {
            placeholder_positions
        },
        paragraph_properties,
        number_properties,
        ..ListLevelMetadata::default()
    }))?;
    // LVLF.jc is the low two bits of the flags.
    bytes[5] |= formatting.alignment as u8;
    if bullet && let [character] = text[..] {
        bytes[label_start + 2..label_start + 4].copy_from_slice(&character.to_le_bytes());
    }
    Ok(bytes)
}

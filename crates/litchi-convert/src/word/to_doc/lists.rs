//! List definitions and instances of the DOC target.

use litchi_doc::parts::numbering::{ListAlignment, ListFollowCharacter, ListStructureMetadata};
use litchi_doc::writer::{
    ListFormatOverride, ListLevel as DocListLevel, ListLevelFormatting, ListStructure,
    NumberFormat, ParagraphFormatting,
};

use super::Writer;
use super::formatting::tab_stops;
use crate::error::Result;
use crate::report::{Category, Location, Reason};
use crate::word::model::{LevelAlignment, LevelSuffix, LevelText, ListKind, ListLevel};

/// The highest number at which a DOC list starts.
const MAX_START: u32 = 32_767;

fn doc_level(level: &ListLevel) -> DocListLevel {
    let format = NumberFormat::try_from(level.format.0).unwrap_or(NumberFormat::Arabic);
    let mut doc = DocListLevel::new(level.start.min(MAX_START), format);
    doc.number_text = level
        .text
        .iter()
        .map(|part| match part {
            LevelText::Literal(text) => text.clone(),
            LevelText::Level(level) => format!("%{}", u16::from(*level) + 1),
        })
        .collect();
    doc.indent_left = level.paragraph.indent_left.unwrap_or(0);
    doc.indent_hanging = level
        .paragraph
        .indent_first_line
        .map_or(0, i32::saturating_neg);
    doc
}

impl Writer<'_, '_, '_> {
    fn level_formatting(&self, number: usize, level: &ListLevel) -> ListLevelFormatting {
        let chars = |value: Option<i32>| value.and_then(|n| i16::try_from(n).ok());
        ListLevelFormatting {
            alignment: match level.alignment {
                LevelAlignment::Left => ListAlignment::Left,
                LevelAlignment::Center => ListAlignment::Center,
                LevelAlignment::Right => ListAlignment::Right,
            },
            follow_character: match level.suffix {
                LevelSuffix::Tab => ListFollowCharacter::Tab,
                LevelSuffix::Space => ListFollowCharacter::Space,
                LevelSuffix::Nothing => ListFollowCharacter::Nothing,
            },
            legal_numbering: level.legal,
            // Restarting after every higher level is the default.
            restart_limit: level
                .restart_after
                .filter(|after| usize::from(*after) < number),
            paragraph: ParagraphFormatting {
                left_indent: level.paragraph.indent_left,
                right_indent: level.paragraph.indent_right,
                first_line_indent: level.paragraph.indent_first_line,
                left_indent_chars: chars(level.paragraph.indent_left_chars),
                right_indent_chars: chars(level.paragraph.indent_right_chars),
                first_line_indent_chars: chars(level.paragraph.indent_first_line_chars),
                tab_stops_to_add: tab_stops(&level.paragraph.tabs),
                ..ParagraphFormatting::default()
            },
            number: self.character_values(level.run.clone()),
        }
    }

    pub(super) fn lists(&mut self) -> Result<()> {
        let model = self.model;
        for definition in &model.numbering.definitions {
            let mut structure = ListStructure::new(definition.id);
            structure.template_id = definition.template.unwrap_or(0);
            let levels = definition.levels.get(..9).unwrap_or(&definition.levels);
            let mut levels = levels.to_vec();
            for level in &mut levels {
                self.limit_paragraph(&mut level.paragraph);
                if level.start > MAX_START {
                    self.lost.note(Category::Numbering, "list start");
                }
            }
            structure.levels = levels.iter().map(doc_level).collect();
            structure
                .levels
                .resize_with(9, || DocListLevel::new(1, NumberFormat::Arabic));
            let formatting = levels
                .iter()
                .enumerate()
                .map(|(number, level)| self.level_formatting(number, level))
                .collect();
            self.builder.add_formatted_list(
                structure,
                ListStructureMetadata {
                    hybrid: definition.kind == ListKind::HybridMulti,
                    ..ListStructureMetadata::default()
                },
                formatting,
            );
        }
        for (index, instance) in self.model.numbering.instances.iter().enumerate() {
            let Some(definition) = self.model.numbering.definitions.get(instance.definition) else {
                continue;
            };
            let lfo_id = u32::try_from(index + 1).unwrap_or(u32::MAX);
            let lfo = ListFormatOverride::new(definition.id, lfo_id);
            if instance.start_overrides.is_empty() {
                self.builder.add_list_override(lfo);
            } else if self
                .builder
                .add_list_override_start_values(lfo, &instance.start_overrides)
                .is_err()
            {
                self.recorder.degraded(
                    Category::Numbering,
                    Location::Document,
                    Reason::NotRepresentable,
                )?;
            }
        }
        self.recorder.converted(
            Category::Numbering,
            self.model.numbering.definitions.len() as u64,
        );
        Ok(())
    }
}

//! DOC stylesheet and list tables as model styles and numbering.

use std::collections::HashSet;

use litchi_doc::parts::chp::CharacterProperties;
use litchi_doc::parts::numbering::ListFollowCharacter;
use litchi_doc::parts::pap::{ParagraphFlags, ParagraphProperties};
use litchi_doc::parts::styles::StyleKind as DocStyleKind;

use super::{Reader, props};
use crate::Result;
use crate::report::{Category, Location, Reason};
use crate::word::model::{
    BuiltinStyle, LevelAlignment, LevelSuffix, LevelText, ListDefinition, ListInstance, ListKind,
    ListLevel, NumberFormat, NumberingRef, ParaProps, RunProps, Style, StyleKind,
};

/// The OOXML style identifier Word derives from a style name.
pub(crate) fn style_id(name: &str, taken: &mut HashSet<String>) -> String {
    let base: String = name.chars().filter(|c| c.is_alphanumeric()).collect();
    let base = if base.is_empty() {
        "Style".to_owned()
    } else {
        base
    };
    let mut candidate = base.clone();
    let mut suffix = 1u32;
    while !taken.insert(candidate.clone()) {
        suffix += 1;
        candidate = format!("{base}{suffix}");
    }
    candidate
}

/// The built-in identity of a DOC style identifier (`sti`).
pub(crate) const fn builtin_style(sti: u16) -> Option<BuiltinStyle> {
    match sti {
        0 => Some(BuiltinStyle::Normal),
        1..=9 => Some(BuiltinStyle::Heading(sti as u8)),
        65 => Some(BuiltinStyle::DefaultParagraphFont),
        105 => Some(BuiltinStyle::TableNormal),
        107 => Some(BuiltinStyle::NoList),
        0x0FFE.. => None,
        _ => Some(BuiltinStyle::Other(sti)),
    }
}

impl Reader<'_, '_, '_> {
    pub(super) fn read_styles(&mut self) -> Result<()> {
        let Some(sheet) = self.document.stylesheet() else {
            return Ok(());
        };
        let header = sheet.header().clone();
        let default_font = |reader: &Self, index: i16| {
            u16::try_from(index)
                .ok()
                .and_then(|index| props::FontNames::font(reader, index))
        };
        let ascii = default_font(self, header.ascii_font);
        let other = default_font(self, header.other_font);
        let east_asia = default_font(self, header.east_asian_font);
        self.model.defaults.run.fonts.ascii = ascii;
        self.model.defaults.run.fonts.high_ansi = other;
        self.model.defaults.run.fonts.east_asia = east_asia;

        let mut taken = HashSet::new();
        // Styles are referenced by identifier, but readers such as
        // LibreOffice resolve them by name ([ECMA-376] 17.7.4.9 does not
        // require names to be unique), so a repeated name is numbered.
        let mut names = HashSet::new();
        let mut renamed = false;
        let definitions: Vec<_> = sheet.styles().iter().flatten().cloned().collect();
        for definition in &definitions {
            let kind = match definition.kind {
                DocStyleKind::Paragraph => StyleKind::Paragraph,
                DocStyleKind::Character => StyleKind::Character,
                DocStyleKind::Table => StyleKind::Table,
                DocStyleKind::Numbering => StyleKind::Numbering,
            };
            let builtin = builtin_style(definition.invariant_id);
            let id = match builtin {
                Some(BuiltinStyle::Normal) => {
                    taken.insert("Normal".to_owned());
                    "Normal".to_owned()
                },
                _ => style_id(&definition.name, &mut taken),
            };
            let name = unique_name(&definition.name, &mut names);
            renamed |= name != definition.name;
            self.styles
                .insert(definition.index, self.model.styles.len());
            self.model.styles.push(Style {
                id,
                name,
                kind,
                based_on: None,
                next: None,
                linked: None,
                builtin,
                is_default: matches!(
                    builtin,
                    Some(
                        BuiltinStyle::Normal
                            | BuiltinStyle::DefaultParagraphFont
                            | BuiltinStyle::TableNormal
                            | BuiltinStyle::NoList
                    )
                ),
                hidden: definition.flags.hidden,
                semi_hidden: definition.flags.semi_hidden,
                unhide_when_used: definition.flags.unhide_when_used,
                quick_format: definition.flags.quick_format,
                locked: definition.flags.locked,
                priority: definition.post_2000.as_ref().map(|post| post.priority),
                run: RunProps::default(),
                paragraph: ParaProps::default(),
                table: None,
            });
        }
        for definition in &definitions {
            let Some(&index) = self.styles.get(&definition.index) else {
                continue;
            };
            let based_on = definition
                .base_style
                .and_then(|base| self.styles.get(&base).copied());
            let next = self
                .styles
                .get(&definition.next_style)
                .copied()
                .filter(|next| *next != index);
            let linked = definition
                .post_2000
                .as_ref()
                .and_then(|post| post.linked_style)
                .and_then(|linked| self.styles.get(&linked).copied());
            let (run, paragraph) = match definition.kind {
                DocStyleKind::Paragraph => {
                    let own_run = self.run_base(definition.index, None);
                    let (own_para, pap) = self.para_base(definition.index).clone();
                    let (base_run, base_para) = match definition.base_style {
                        Some(base) if self.styles.contains_key(&base) => {
                            (self.run_base(base, None), self.para_base(base).0.clone())
                        },
                        _ => (
                            self.run_base(u16::MAX, None),
                            props::para_props(
                                &ParagraphProperties::default(),
                                ParagraphFlags::default(),
                            ),
                        ),
                    };
                    let mut paragraph = own_para.minus(&base_para);
                    paragraph.style = None;
                    paragraph.numbering = self.numbering_ref(&pap, Location::Document)?;
                    let mut run = own_run.minus(&base_run);
                    run.style = None;
                    (run, paragraph)
                },
                DocStyleKind::Character => {
                    let own = self.character_style_run(definition.index);
                    let base = match definition.base_style {
                        Some(base) => self.character_style_run(base),
                        None => self.run_base(u16::MAX, None),
                    };
                    let mut run = own.minus(&base);
                    run.style = None;
                    (run, ParaProps::default())
                },
                DocStyleKind::Table | DocStyleKind::Numbering => {
                    (RunProps::default(), ParaProps::default())
                },
            };
            let style = &mut self.model.styles[index];
            style.based_on = based_on.filter(|base| *base != index);
            style.next = next;
            style.linked = linked;
            style.run = run;
            style.paragraph = paragraph;
            self.recorder.converted(Category::Styles, 1);
        }
        if renamed {
            self.recorder
                .degraded(Category::Styles, Location::Document, Reason::Approximated)?;
        }
        Ok(())
    }

    /// The fully resolved run formatting of character style `index`.
    fn character_style_run(&mut self, index: u16) -> RunProps {
        let (chp, adjusted) = self
            .document
            .conversion_style(None, Some(index))
            .unwrap_or_default();
        if adjusted {
            self.adjusted_styles.insert(index);
        }
        props::run_props(&chp, &*self)
    }

    /// The model list membership of a paragraph property set.
    pub(super) fn numbering_ref(
        &mut self,
        pap: &ParagraphProperties,
        location: Location,
    ) -> Result<Option<NumberingRef>> {
        let Some(lfo) = pap.list_format_override else {
            return Ok(None);
        };
        let level = pap.list_level.unwrap_or(0);
        if lfo == 0 {
            return Ok(Some(NumberingRef {
                instance: None,
                level: level.min(8),
            }));
        }
        // sprmPIlvl 12 skips numbering. Writer also displays the reserved
        // levels 9–11 as body text. numId=0 cancels a numbered base style.
        if level >= 9 {
            // sprmPIlfo 0xF801 (-2047) already excludes the paragraph from lists.
            if (9..=11).contains(&level) && lfo != -2047 {
                self.recorder.degraded(
                    Category::Numbering,
                    location,
                    Reason::ProducerOptionalValueIgnored {
                        field: "sprmPIlvl",
                        value: u32::from(level),
                    },
                )?;
            }
            return Ok(Some(NumberingRef {
                instance: None,
                level: 0,
            }));
        }
        Ok(self
            .lists
            .get(&lfo.unsigned_abs())
            .map(|&instance| NumberingRef {
                instance: Some(instance),
                level,
            }))
    }

    pub(super) fn read_numbering(&mut self) -> Result<()> {
        let Some(tables) = self.document.list_tables() else {
            return Ok(());
        };
        // [MS-DOC] 2.9.150 and 2.9.133 limit a start value to 0..=0x7FFF.
        // One beyond it is written as stored, but Word and LibreOffice count
        // from different substitutes, so the numbers shown may differ.
        let out_of_range = |start: u32| start > 0x7FFF;
        let mut start_out_of_range = false;
        let default_run = props::run_props(&CharacterProperties::default(), &*self);
        let default_para =
            props::para_props(&ParagraphProperties::default(), ParagraphFlags::default());
        let mut definitions = Vec::new();
        for (index, structure) in tables.structures().iter().enumerate() {
            let metadata = tables.metadata().definition(index);
            let kind = if structure.is_simple {
                ListKind::Single
            } else if metadata.is_some_and(|metadata| metadata.hybrid) {
                ListKind::HybridMulti
            } else {
                ListKind::Multi
            };
            let mut levels = Vec::new();
            for level in &structure.levels {
                let level_metadata = u8::try_from(levels.len())
                    .ok()
                    .and_then(|number| tables.metadata().level(index, number));
                let paragraph = level_metadata
                    .and_then(|metadata| {
                        let group = &metadata.paragraph_properties;
                        let pap = ParagraphProperties::from_sprm(group).ok()?;
                        let stated = ParagraphFlags::from_sprm(group);
                        Some(props::para_props(&pap, stated).minus(&default_para))
                    })
                    .unwrap_or_default();
                let run = level_metadata
                    .and_then(|metadata| {
                        CharacterProperties::for_conversion(&metadata.number_properties)
                            .ok()
                            .map(|(p, _)| p)
                    })
                    .map(|chp| props::run_props(&chp, &*self).minus(&default_run))
                    .unwrap_or_default();
                let suffix = level_metadata.map_or(LevelSuffix::Tab, |metadata| {
                    match metadata.follow_character {
                        ListFollowCharacter::Tab => LevelSuffix::Tab,
                        ListFollowCharacter::Space => LevelSuffix::Space,
                        ListFollowCharacter::Nothing => LevelSuffix::Nothing,
                    }
                });
                let restart_after = level_metadata.and_then(|metadata| {
                    metadata.restart_limit.or(metadata.no_restart.then_some(0))
                });
                start_out_of_range |= !matches!(
                    level.number_format,
                    litchi_doc::parts::numbering::NumberFormat::Bullet
                        | litchi_doc::parts::numbering::NumberFormat::None
                ) && out_of_range(level.start_at);
                levels.push(ListLevel {
                    start: level.start_at,
                    format: NumberFormat(level.number_format as u8),
                    text: level_text(&level.number_text),
                    alignment: match level.alignment {
                        litchi_doc::parts::numbering::ListAlignment::Left => LevelAlignment::Left,
                        litchi_doc::parts::numbering::ListAlignment::Center => {
                            LevelAlignment::Center
                        },
                        litchi_doc::parts::numbering::ListAlignment::Right => LevelAlignment::Right,
                    },
                    suffix,
                    restart_after,
                    legal: level_metadata.is_some_and(|metadata| metadata.legal_numbering),
                    style: None,
                    paragraph,
                    run,
                });
            }
            definitions.push(ListDefinition {
                id: structure.list_id,
                template: Some(structure.template_id).filter(|id| *id != 0),
                kind,
                levels,
                name: self
                    .document
                    .list_name_for_definition_index(index)
                    .filter(|name| !name.is_empty())
                    .map(str::to_owned),
            });
        }
        let mut instances = Vec::new();
        for (index, lfo) in tables.overrides().iter().enumerate() {
            let Some(definition) = definitions
                .iter()
                .position(|definition| definition.id == lfo.list_id)
            else {
                continue;
            };
            let start_overrides = lfo
                .level_overrides
                .iter()
                .filter_map(|level| level.start_at.map(|start| (level.level.min(8), start)))
                .collect::<Vec<_>>();
            start_out_of_range |= start_overrides
                .iter()
                .any(|(_, start)| out_of_range(*start));
            if let Ok(ilfo) = u16::try_from(index + 1) {
                self.lists.insert(ilfo, instances.len());
            }
            instances.push(ListInstance {
                definition,
                start_overrides,
            });
        }
        self.recorder
            .converted(Category::Numbering, definitions.len() as u64);
        self.model.numbering.definitions = definitions;
        self.model.numbering.instances = instances;
        if start_out_of_range {
            self.recorder.degraded(
                Category::Numbering,
                Location::Document,
                Reason::Approximated,
            )?;
        }
        Ok(())
    }
}

/// Splits a DOC level text into literals and level placeholders.
///
/// `litchi_doc` spells the placeholder characters U+0000 through U+0008 of
/// the level's XST as `%1` through `%9`, the notation of `w:lvlText`; the raw
/// characters are accepted as well.
fn level_text(text: &str) -> Vec<LevelText> {
    let mut parts = Vec::new();
    let mut literal = String::new();
    let mut characters = text.chars().peekable();
    while let Some(character) = characters.next() {
        let level = match character {
            '%' => match characters.peek().and_then(|next| next.to_digit(10)) {
                Some(digit @ 1..=9) => {
                    characters.next();
                    Some(digit - 1)
                },
                _ => None,
            },
            '\0'..='\u{8}' => Some(u32::from(character)),
            _ => None,
        };
        match level.and_then(|level| u8::try_from(level).ok()) {
            Some(level) => {
                if !literal.is_empty() {
                    parts.push(LevelText::Literal(std::mem::take(&mut literal)));
                }
                parts.push(LevelText::Level(level));
            },
            None => literal.push(character),
        }
    }
    if !literal.is_empty() {
        parts.push(LevelText::Literal(literal));
    }
    parts
}

/// `name`, or the first of `name (2)`, `name (3)`, … that no earlier style
/// has, compared without regard to case as Word compares style names.
fn unique_name(name: &str, names: &mut HashSet<String>) -> String {
    if names.insert(name.to_lowercase()) {
        return name.to_owned();
    }
    let mut number = 2usize;
    loop {
        let candidate = format!("{name} ({number})");
        if names.insert(candidate.to_lowercase()) {
            return candidate;
        }
        number += 1;
    }
}

#[cfg(test)]
mod unique_name_tests {
    use super::*;

    #[test]
    fn a_repeated_style_name_is_numbered() {
        let mut names = HashSet::new();
        assert_eq!(unique_name("Body Text 2", &mut names), "Body Text 2");
        assert_eq!(unique_name("body text 2", &mut names), "body text 2 (2)");
        assert_eq!(unique_name("Body Text 2", &mut names), "Body Text 2 (3)");
        assert_eq!(unique_name("Quote", &mut names), "Quote");
    }
}

#[cfg(test)]
mod level_text_tests {
    use super::*;

    #[test]
    fn percent_placeholders_become_level_references() {
        assert_eq!(
            level_text("%1.%2."),
            [
                LevelText::Level(0),
                LevelText::Literal(".".into()),
                LevelText::Level(1),
                LevelText::Literal(".".into()),
            ]
        );
        assert_eq!(
            level_text("(\u{2})"),
            [
                LevelText::Literal("(".into()),
                LevelText::Level(2),
                LevelText::Literal(")".into()),
            ]
        );
        assert_eq!(level_text("100%0%"), [LevelText::Literal("100%0%".into())]);
    }
}

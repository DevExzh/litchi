use super::super::model::{
    LevelOverrideDetail, ListAlignment, ListFormatOverride, ListFormatOverrideMetadata, ListLevel,
    ListLevelMetadata, ListLevelOverride, ListLevelOverrideMetadata, ListStructure,
    ListStructureMetadata, ListTablesMetadata,
};
use super::*;
use crate::cp_range::CpRange;
use crate::parts::pap::{LegacyAutoNumbering, ParagraphProperties};

/// One synthetic `LVL`: start value, format, level text with `%N`
/// placeholders (one-based levels), and the `LVLF` flags the resolver reads.
#[derive(Clone)]
struct Lvl {
    start: u32,
    format: NumberFormat,
    text: &'static str,
    legal: bool,
    restart_limit: Option<u8>,
}

fn lvl(start: u32, format: NumberFormat, text: &'static str) -> Lvl {
    Lvl {
        start,
        format,
        text,
        legal: false,
        restart_limit: None,
    }
}

/// Encode `%N` placeholders as `rgtchar` units and `rgbxchNums` positions.
fn encode(text: &str) -> (Vec<u16>, [u8; 9]) {
    let mut units = Vec::new();
    let mut positions = [0u8; 9];
    let mut count = 0;
    let mut characters = text.chars().peekable();
    while let Some(character) = characters.next() {
        if character == '%'
            && let Some(digit) = characters.peek().and_then(|next| next.to_digit(10))
        {
            characters.next();
            units.push(digit as u16 - 1);
            positions[count] = units.len() as u8;
            count += 1;
        } else {
            let mut buffer = [0u16; 2];
            units.extend_from_slice(character.encode_utf16(&mut buffer));
        }
    }
    (units, positions)
}

fn parts(index: u8, spec: &Lvl) -> (ListLevel, ListLevelMetadata, Vec<u16>) {
    let (units, positions) = encode(spec.text);
    (
        ListLevel {
            start_at: spec.start,
            number_format: spec.format,
            alignment: ListAlignment::Left,
            level: index,
            follow_char: 0,
            indent_left: 0,
            indent_hanging: 0,
            number_text: spec.text.to_owned(),
        },
        ListLevelMetadata {
            legal_numbering: spec.legal,
            no_restart: spec.restart_limit.is_some(),
            restart_limit: spec.restart_limit,
            placeholder_positions: positions,
            ..ListLevelMetadata::default()
        },
        units,
    )
}

/// An `LFOLVL`: level, `fStartAt` with its start value, and an optional
/// replacement `LVL`.
struct Override {
    level: u8,
    start_at: Option<u32>,
    format: Option<Lvl>,
}

#[derive(Default)]
struct Tables {
    definitions: Vec<(u32, Vec<Lvl>)>,
    overrides: Vec<(u32, Vec<Override>)>,
}

impl Tables {
    fn definition(mut self, lsid: u32, levels: Vec<Lvl>) -> Self {
        self.definitions.push((lsid, levels));
        self
    }

    fn lfo(mut self, lsid: u32, overrides: Vec<Override>) -> Self {
        self.overrides.push((lsid, overrides));
        self
    }

    fn build(self) -> ListTables {
        let mut metadata = ListTablesMetadata::default();
        let mut list_structures = Vec::new();
        for (lsid, specs) in self.definitions {
            let mut levels = Vec::new();
            let mut level_metadata = Vec::new();
            let mut texts = Vec::new();
            for (index, spec) in specs.iter().enumerate() {
                let (level, meta, units) = parts(index as u8, spec);
                levels.push(level);
                level_metadata.push(meta);
                texts.push(units);
            }
            list_structures.push(ListStructure {
                list_id: lsid,
                template_id: lsid,
                is_simple: levels.len() == 1,
                levels,
            });
            metadata.definitions.push(ListStructureMetadata::default());
            metadata.levels.push(level_metadata);
            metadata.level_texts.push(texts);
        }
        let mut list_overrides = Vec::new();
        for (index, (lsid, items)) in self.overrides.into_iter().enumerate() {
            let mut level_overrides = Vec::new();
            let mut override_metadata = ListFormatOverrideMetadata::default();
            let mut details = Vec::new();
            for item in items {
                let replacement = item.format.as_ref().map(|spec| parts(item.level, spec));
                level_overrides.push(ListLevelOverride {
                    level: item.level,
                    start_at: if replacement.is_some() {
                        None
                    } else {
                        item.start_at
                    },
                    format: replacement.as_ref().map(|(level, _, _)| level.clone()),
                });
                override_metadata.levels.push(ListLevelOverrideMetadata {
                    formatting: replacement.as_ref().map(|(_, meta, _)| meta.clone()),
                    ..ListLevelOverrideMetadata::default()
                });
                details.push(LevelOverrideDetail {
                    start_at_flag: item.start_at.is_some(),
                    text: replacement.map(|(_, _, units)| units),
                });
            }
            list_overrides.push(ListFormatOverride {
                list_id: lsid,
                override_count: level_overrides.len() as u8,
                lfo_id: index as u32 + 1,
                level_overrides,
            });
            metadata.overrides.push(override_metadata);
            metadata.override_details.push(details);
        }
        ListTables {
            list_structures,
            list_overrides,
            metadata,
        }
    }
}

fn paragraph(lfo: i16, level: u8, cp: u32) -> Paragraph {
    let mut paragraph = Paragraph::new(String::new());
    paragraph.set_properties(ParagraphProperties {
        list_format_override: Some(lfo),
        list_level: Some(level),
        ..ParagraphProperties::default()
    });
    paragraph.set_cp_range(CpRange::new(cp, cp + 1), true);
    paragraph
}

/// The labels of `(lfo, level)` paragraphs, all in one story.
fn labels(tables: &ListTables, paragraphs: &[(i16, u8)]) -> Vec<String> {
    let mut resolver = ListLabelResolver::new(Some(tables), vec![(0, 1000)]);
    paragraphs
        .iter()
        .enumerate()
        .map(|(index, &(lfo, level))| {
            match resolver.resolve(&paragraph(lfo, level, index as u32)) {
                Ok(Some(label)) => label.text().to_owned(),
                Ok(None) => "-".to_owned(),
                Err(error) => format!("error: {error}"),
            }
        })
        .collect()
}

fn outline() -> Vec<Lvl> {
    vec![
        lvl(1, NumberFormat::Arabic, "%1."),
        lvl(1, NumberFormat::Arabic, "%1.%2."),
        lvl(1, NumberFormat::LowerLetter, "(%3)"),
    ]
}

#[test]
fn levels_restart_after_a_more_significant_level() {
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(7, vec![])
        .build();
    assert_eq!(
        labels(
            &tables,
            &[(1, 0), (1, 1), (1, 1), (1, 2), (1, 0), (1, 1), (1, 2)]
        ),
        ["1.", "1.1.", "1.2.", "(a)", "2.", "2.1.", "(a)"]
    );
}

#[test]
fn no_restart_keeps_counting_up_to_the_restart_limit() {
    let mut levels = outline();
    levels[1].restart_limit = Some(0);
    levels[2].restart_limit = Some(1);
    let tables = Tables::default()
        .definition(7, levels)
        .lfo(7, vec![])
        .build();
    assert_eq!(
        labels(
            &tables,
            &[
                (1, 0),
                (1, 1),
                (1, 2),
                (1, 0),
                (1, 1),
                (1, 2),
                (1, 1),
                (1, 2)
            ]
        ),
        ["1.", "1.1.", "(a)", "2.", "2.2.", "(a)", "2.3.", "(b)"]
    );
}

#[test]
fn start_override_restarts_on_first_use_and_shares_the_definition_counter() {
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(7, vec![])
        .lfo(
            7,
            vec![Override {
                level: 0,
                start_at: Some(1),
                format: None,
            }],
        )
        .build();
    assert_eq!(
        labels(&tables, &[(1, 0), (1, 0), (2, 0), (2, 0), (1, 0), (-2, 0)]),
        ["1.", "2.", "1.", "2.", "3.", "4."]
    );
}

#[test]
fn lists_continue_across_other_lists() {
    let tables = Tables::default()
        .definition(7, outline())
        .definition(8, vec![lvl(1, NumberFormat::UpperRoman, "%1.")])
        .lfo(7, vec![])
        .lfo(8, vec![])
        .build();
    assert_eq!(
        labels(&tables, &[(1, 0), (2, 0), (2, 0), (1, 0), (0, 0), (1, 0)]),
        ["1.", "I.", "II.", "2.", "-", "3."]
    );
}

#[test]
fn formatting_override_replaces_the_level_and_its_start_only_with_start_at() {
    let replacement = lvl(5, NumberFormat::UpperLetter, "%1)");
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(
            7,
            vec![Override {
                level: 0,
                start_at: None,
                format: Some(replacement.clone()),
            }],
        )
        .lfo(
            7,
            vec![Override {
                level: 0,
                start_at: Some(5),
                format: Some(replacement),
            }],
        )
        .build();
    assert_eq!(
        labels(&tables, &[(1, 0), (1, 0), (2, 0), (2, 0)]),
        ["A)", "B)", "E)", "F)"]
    );
}

#[test]
fn legal_numbering_shows_upper_levels_in_arabic() {
    let mut legal = lvl(1, NumberFormat::Arabic, "%1.%2");
    legal.legal = true;
    let tables = Tables::default()
        .definition(
            7,
            vec![
                lvl(1, NumberFormat::UpperRoman, "%1."),
                legal,
                lvl(1, NumberFormat::LowerRoman, "%1.%3"),
            ],
        )
        .lfo(7, vec![])
        .build();
    assert_eq!(
        labels(&tables, &[(1, 0), (1, 0), (1, 1), (1, 2)]),
        ["I.", "II.", "2.1", "II.i"]
    );
}

#[test]
fn number_formats_render_as_word_shows_them() {
    let tables = Tables::default()
        .definition(1, vec![lvl(1, NumberFormat::UpperRoman, "%1.")])
        .definition(2, vec![lvl(26, NumberFormat::LowerLetter, "%1)")])
        .definition(3, vec![lvl(9, NumberFormat::DecimalZero, "%1")])
        .definition(4, vec![lvl(1, NumberFormat::NumberInDash, "%1")])
        .definition(5, vec![lvl(4, NumberFormat::LowerRoman, "(%1)")])
        .lfo(1, vec![])
        .lfo(2, vec![])
        .lfo(3, vec![])
        .lfo(4, vec![])
        .lfo(5, vec![])
        .build();
    assert_eq!(
        labels(
            &tables,
            &[
                (1, 0),
                (1, 0),
                (1, 0),
                (1, 0),
                (2, 0),
                (2, 0),
                (3, 0),
                (3, 0),
                (4, 0),
                (5, 0)
            ]
        ),
        [
            "I.", "II.", "III.", "IV.", "z)", "aa)", "09", "10", "- 1 -", "(iv)"
        ]
    );
}

#[test]
fn a_list_that_starts_below_its_first_level_counts_the_upper_level() {
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(7, vec![])
        .build();
    assert_eq!(
        labels(&tables, &[(1, 1), (1, 1), (1, 0), (1, 2), (1, 1)]),
        ["1.1.", "1.2.", "2.", "(a)", "2.2."]
    );
}

#[test]
fn skipped_and_unlisted_paragraphs_show_no_label_and_do_not_count() {
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(7, vec![])
        .build();
    assert_eq!(
        labels(&tables, &[(1, 0), (1, 12), (-2047, 0), (0, 0), (1, 0)]),
        ["1.", "-", "-", "-", "2."]
    );
}

#[test]
fn legacy_autonumbering_does_not_number_a_paragraph() {
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(7, vec![])
        .build();
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10)]);
    let mut legacy = paragraph(0, 12, 0);
    let mut properties = legacy.properties().clone();
    properties.legacy_autonumbering = Some(LegacyAutoNumbering::default());
    legacy.set_properties(properties);
    assert_eq!(resolver.resolve(&legacy), Ok(None));
    let mut plain = Paragraph::new(String::new());
    plain.set_properties(ParagraphProperties {
        legacy_autonumbering: Some(LegacyAutoNumbering::default()),
        ..ParagraphProperties::default()
    });
    assert_eq!(resolver.resolve(&plain), Ok(None));
}

#[test]
fn every_story_keeps_its_own_counters() {
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(7, vec![])
        .build();
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10), (10, 20)]);
    let texts: Vec<_> = [0, 1, 10, 11]
        .into_iter()
        .map(|cp| {
            resolver
                .resolve(&paragraph(1, 0, cp))
                .unwrap()
                .unwrap()
                .text()
                .to_owned()
        })
        .collect();
    assert_eq!(texts, ["1.", "2.", "1.", "2."]);
}

#[test]
fn bullets_show_their_character_and_only_symbol_font_bullets_are_mapped() {
    let bullets = ["\u{F0B7}", "\u{2022}", "\u{25CF}", "\u{F0A7}"];
    let mut tables = Tables::default();
    for (index, bullet) in bullets.iter().enumerate() {
        tables = tables
            .definition(index as u32, vec![lvl(1, NumberFormat::Bullet, bullet)])
            .lfo(index as u32, vec![]);
    }
    let tables = tables.build();
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10)]);
    let labels: Vec<_> = (1..=4)
        .map(|lfo| {
            let label = resolver
                .resolve(&paragraph(lfo, 0, lfo as u32))
                .unwrap()
                .unwrap();
            assert_eq!(label.kind(), ListLabelKind::Bullet);
            assert_eq!(label.arabic_marker(), None);
            label.text().to_owned()
        })
        .collect();
    assert_eq!(labels, ["\u{B7}", "\u{2022}", "\u{25CF}", "\u{A7}"]);
}

#[test]
fn a_start_override_applies_only_to_the_first_paragraph_of_its_lfo() {
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(7, vec![])
        .lfo(
            7,
            vec![Override {
                level: 1,
                start_at: Some(5),
                format: None,
            }],
        )
        .lfo(
            7,
            vec![Override {
                level: 1,
                start_at: Some(5),
                format: None,
            }],
        )
        .build();
    // LFO 2 is first used at level 0, so its level-1 start value never
    // applies; LFO 3 is first used at level 1 and restarts it at 5.
    assert_eq!(
        labels(&tables, &[(1, 0), (1, 1), (2, 0), (2, 1), (3, 1), (3, 1)]),
        ["1.", "1.1.", "2.", "2.1.", "2.5.", "2.6."]
    );
}

#[test]
fn control_characters_outside_placeholders_show_nothing() {
    let tables = Tables::default()
        .definition(7, vec![lvl(1, NumberFormat::Arabic, "%1")])
        .lfo(7, vec![])
        .build();
    let mut tables = tables;
    // `%1`, then a stray level-0 unit, a tab and `)` that `rgbxchNums`
    // does not name as placeholders.
    tables.metadata.level_texts[0][0] = vec![0, 0, 3, 0x09, 0x29];
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10)]);
    let label = resolver.resolve(&paragraph(1, 0, 0)).unwrap().unwrap();
    assert_eq!(label.text(), "1 )");
    assert!(!label.text().chars().any(|c| c.is_ascii_control()));
}

#[test]
fn a_first_bullet_paragraph_below_the_first_level_counts_the_upper_level() {
    // As LibreOffice shows it: a level-1 bullet before any level-0
    // paragraph makes the next level-0 paragraph `2.`.
    let tables = Tables::default()
        .definition(
            7,
            vec![
                lvl(1, NumberFormat::Arabic, "%1."),
                lvl(1, NumberFormat::Bullet, "\u{2022}"),
            ],
        )
        .lfo(7, vec![])
        .build();
    assert_eq!(
        labels(&tables, &[(1, 1), (1, 0), (1, 0)]),
        ["\u{2022}", "2.", "3."]
    );
}

#[test]
fn hidden_and_deleted_list_paragraphs_are_counted() {
    use crate::parts::chp::CharacterProperties;
    let tables = Tables::default()
        .definition(7, outline())
        .lfo(7, vec![])
        .build();
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10)]);
    let mut texts = Vec::new();
    for (cp, properties) in [
        CharacterProperties::default(),
        CharacterProperties {
            is_vanish: Some(true),
            ..CharacterProperties::default()
        },
        CharacterProperties {
            is_revision_deleted: Some(true),
            ..CharacterProperties::default()
        },
        CharacterProperties::default(),
    ]
    .into_iter()
    .enumerate()
    {
        let mut item = paragraph(1, 0, cp as u32);
        item.set_runs(vec![crate::paragraph::Run::new(
            "text".to_owned(),
            properties,
        )]);
        texts.push(resolver.resolve(&item).unwrap().unwrap().text().to_owned());
    }
    assert_eq!(texts, ["1.", "2.", "3.", "4."]);
}

#[test]
fn arabic_marker_requires_only_the_own_number_and_a_delimiter() {
    let tables = Tables::default()
        .definition(
            7,
            vec![
                lvl(3, NumberFormat::Arabic, "%1)"),
                lvl(1, NumberFormat::Arabic, "%1.%2"),
                lvl(1, NumberFormat::Arabic, "Step %3:"),
            ],
        )
        .lfo(7, vec![])
        .build();
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10)]);
    let markers: Vec<_> = [0u8, 1, 2]
        .into_iter()
        .map(|level| {
            resolver
                .resolve(&paragraph(1, level, u32::from(level)))
                .unwrap()
                .unwrap()
                .arabic_marker()
        })
        .collect();
    assert_eq!(markers, [Some((3, ')')), None, None]);
}

#[test]
fn repaired_bindings_and_unrenderable_labels_are_distinct() {
    let tables = Tables::default()
        .definition(7, vec![lvl(0, NumberFormat::UpperLetter, "%1.")])
        .definition(8, vec![lvl(1, NumberFormat::Ganada, "%1.")])
        .lfo(7, vec![])
        .lfo(8, vec![])
        .build();
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10)]);
    assert_eq!(
        resolver.resolve(&paragraph(1, 0, 0)),
        Err(ListLabelError::NumberOutOfRange {
            format: NumberFormat::UpperLetter,
            number: 0
        })
    );
    assert_eq!(
        resolver.resolve(&paragraph(2, 0, 1)),
        Err(ListLabelError::UnsupportedFormat {
            format: NumberFormat::Ganada
        })
    );
    assert_eq!(resolver.resolve(&paragraph(3, 0, 2)).unwrap(), None);
    assert_eq!(
        resolver.repairs.defects()[0].defect,
        ListLabelDefect::MissingDefinition.into()
    );
    assert_eq!(
        resolver
            .resolve(&paragraph(1, 1, 3))
            .unwrap()
            .unwrap()
            .text(),
        "1."
    );
    assert_eq!(
        resolver.repairs.defects()[1].defect,
        ListLabelDefect::MissingLevel.into()
    );
    let mut empty = ListLabelResolver::new(None, Vec::new());
    assert_eq!(
        empty.resolve(&paragraph(1, 0, 0)),
        Err(ListLabelError::NoListTables)
    );
}

#[test]
fn a_paragraph_without_a_position_cannot_consume_an_unrecorded_repair() {
    let tables = Tables::default()
        .definition(7, vec![lvl(1, NumberFormat::Arabic, "%1.")])
        .lfo(7, vec![])
        .build();
    let mut resolver = ListLabelResolver::new(Some(&tables), Vec::new());
    for (lfo, level) in [(1, 1), (5, 0), (1, 9)] {
        let mut detached = paragraph(lfo, level, 0);
        detached.set_cp_range(None, false);
        assert_eq!(
            resolver.resolve(&detached),
            Err(ListLabelError::MissingParagraphPosition)
        );
    }
    assert!(resolver.counters.is_empty() && resolver.started.is_empty());
    assert!(resolver.repairs.is_clean());
    assert_eq!(
        resolver
            .resolve(&paragraph(1, 0, 0))
            .unwrap()
            .unwrap()
            .text(),
        "1."
    );
}

#[test]
fn missing_levels_use_overrides_and_restart_after_their_parent() {
    let tables = Tables::default()
        .definition(7, vec![lvl(3, NumberFormat::Arabic, "%1.")])
        .lfo(
            7,
            vec![Override {
                level: 1,
                start_at: None,
                format: Some(lvl(7, NumberFormat::UpperLetter, "(%2)")),
            }],
        )
        .build();
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 3)]);
    let overridden = paragraph(1, 1, 0);
    assert!(!resolver.may_repair(overridden.properties()));
    assert_eq!(
        resolver.resolve(&overridden).unwrap().unwrap().text(),
        "(A)"
    );
    assert!(resolver.repairs.is_clean());
    let absent = paragraph(1, 2, 1);
    assert!(resolver.may_repair(absent.properties()));
    assert_eq!(resolver.resolve(&absent).unwrap().unwrap().text(), "1.");
    assert_eq!(
        resolver.repairs.defects()[0].defect,
        ListLabelDefect::MissingLevel.into()
    );
    assert_eq!(
        labels(&tables, &[(1, 1), (1, 1), (1, 2), (1, 0), (1, 1), (1, 2)]),
        ["(A)", "(B)", "1.", "4.", "(A)", "1."]
    );
}

#[test]
fn roman_and_letters_follow_word() {
    assert_eq!(roman(1994).as_deref(), Some("MCMXCIV"));
    assert_eq!(roman(0), None);
    assert_eq!(letters(1, b'A').as_deref(), Some("A"));
    assert_eq!(letters(27, b'a').as_deref(), Some("aa"));
    assert_eq!(letters(53, b'A').as_deref(), Some("AAA"));
    assert_eq!(letters(0, b'A'), None);
}

#[test]
fn english_words() {
    assert_eq!(english_cardinal(21).as_deref(), Some("twenty-one"));
    assert_eq!(english_cardinal(105).as_deref(), Some("one hundred five"));
    assert_eq!(english_ordinal(1).as_deref(), Some("first"));
    assert_eq!(english_ordinal(20).as_deref(), Some("twentieth"));
    assert_eq!(english_ordinal(42).as_deref(), Some("forty-second"));
    assert_eq!(ordinal_suffix(11), "th");
    assert_eq!(ordinal_suffix(22), "nd");
    assert_eq!(capitalized("one".to_owned()), "One");
}

#[test]
fn a_paragraph_whose_label_fails_leaves_the_counters_and_overrides_unused() {
    let mut tables = Tables::default()
        .definition(7, outline())
        .lfo(
            7,
            vec![
                Override {
                    level: 0,
                    start_at: Some(4),
                    format: None,
                },
                Override {
                    level: 2,
                    start_at: None,
                    format: Some(lvl(1, NumberFormat::Arabic, "%3")),
                },
            ],
        )
        .build();
    // The replacement level's text is missing, so every paragraph that
    // needs the deeper level's view fails.
    tables.metadata.override_details[0][1].text = None;
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10)]);
    assert_eq!(
        resolver.resolve(&paragraph(1, 0, 0)),
        Err(ListLabelError::MissingLevelText)
    );
    assert!(
        resolver.started.is_empty(),
        "the start override stays unused"
    );
    assert!(resolver.counters.is_empty(), "nothing was counted");
}

#[test]
fn a_label_that_cannot_be_built_does_not_count() {
    // Level 1 names the deeper level 2; level 0 is upper letters, which
    // cannot show 0.
    let tables = Tables::default()
        .definition(
            7,
            vec![
                lvl(1, NumberFormat::Arabic, "%1."),
                lvl(1, NumberFormat::Arabic, "%1.%3"),
                lvl(1, NumberFormat::Arabic, "%3"),
            ],
        )
        .definition(8, vec![lvl(0, NumberFormat::UpperLetter, "%1.")])
        .lfo(7, vec![])
        .lfo(8, vec![])
        .build();
    assert_eq!(
        labels(&tables, &[(1, 1), (1, 0), (2, 0), (2, 0)]),
        [
            "error: the text of list level 1 refers to the less significant level 2",
            // The failed level-1 paragraph counted nothing above it.
            "1.",
            "error: list number 0 cannot be shown in format UpperLetter",
            "error: list number 0 cannot be shown in format UpperLetter",
        ]
    );
    let mut resolver = ListLabelResolver::new(Some(&tables), vec![(0, 10)]);
    assert!(resolver.resolve(&paragraph(2, 0, 0)).is_err());
    assert!(resolver.counters.is_empty() && resolver.started.is_empty());
}

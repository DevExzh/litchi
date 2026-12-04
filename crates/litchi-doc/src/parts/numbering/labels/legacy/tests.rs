use super::super::{ListLabelError, ListLabelKind, ListLabelResolver};
use super::Legacy;
use crate::cp_range::CpRange;
use crate::paragraph::Paragraph;
use crate::parts::numbering::NumberFormat;
use crate::parts::pap::{LegacyAutoNumbering, LegacyNumbering, ParagraphProperties};
use crate::section::OutlineNumbering;

/// A descriptor of `format` starting at `start` with text around the
/// number.
fn descriptor(format: NumberFormat, start: u16, prefix: &str, suffix: &str) -> LegacyAutoNumbering {
    LegacyAutoNumbering {
        number_format: format,
        start_at: start,
        prefix: prefix.to_owned(),
        suffix: suffix.to_owned(),
        ..LegacyAutoNumbering::default()
    }
}

/// One synthetic paragraph.
#[derive(Clone, Default)]
struct Para {
    level: Option<u8>,
    descriptor: Option<LegacyAutoNumbering>,
    style_level: Option<u8>,
    style_descriptor: Option<LegacyAutoNumbering>,
    in_table: bool,
    cell_end: bool,
    row_end: bool,
}

fn own(level: u8, descriptor: Option<LegacyAutoNumbering>) -> Para {
    Para {
        level: Some(level),
        descriptor,
        ..Para::default()
    }
}

fn plain() -> Para {
    Para::default()
}

fn paragraph(spec: &Para, cp: u32) -> Paragraph {
    let mut paragraph = Paragraph::new(String::new());
    let mut numbering = LegacyNumbering::default();
    numbering.level = spec.level;
    numbering.style_level = spec.style_level;
    numbering.style_descriptor = spec.style_descriptor.clone();
    paragraph.set_properties(ParagraphProperties {
        legacy_autonumbering: spec.descriptor.clone(),
        legacy_numbering: numbering,
        in_table: spec.in_table,
        is_table_cell_end: spec.cell_end,
        is_table_row_end: spec.row_end,
        ..ParagraphProperties::default()
    });
    paragraph.set_cp_range(CpRange::new(cp, cp + 1), true);
    paragraph
}

/// The label texts of `paragraphs` (one character each, from position 0)
/// over `sections`; `-` for no label.
fn labels_in(
    sections: Vec<(u32, u32, Option<&OutlineNumbering>)>,
    paragraphs: &[Para],
) -> Vec<String> {
    let mut resolver =
        ListLabelResolver::with_legacy(None, vec![(0, 1000)], Some(Legacy::new(sections)));
    paragraphs
        .iter()
        .enumerate()
        .map(
            |(index, spec)| match resolver.resolve(&paragraph(spec, index as u32)) {
                Ok(Some(label)) => label.text().to_owned(),
                Ok(None) => "-".to_owned(),
                Err(error) => format!("error: {error}"),
            },
        )
        .collect()
}

fn labels(paragraphs: &[Para]) -> Vec<String> {
    labels_in(vec![(0, 1000, None)], paragraphs)
}

fn numbered() -> Option<LegacyAutoNumbering> {
    Some(descriptor(NumberFormat::Arabic, 1, "", "."))
}

fn outline(levels: &[LegacyAutoNumbering], restart: bool) -> OutlineNumbering {
    let mut all: [LegacyAutoNumbering; 9] = Default::default();
    for (slot, level) in all.iter_mut().zip(levels) {
        *slot = level.clone();
    }
    OutlineNumbering {
        levels: all,
        restart_each_section: restart,
    }
}

#[test]
fn a_run_of_numbered_paragraphs_counts_and_a_plain_paragraph_ends_it() {
    let labels = labels(&[
        own(10, numbered()),
        own(10, numbered()),
        // Level 12 keeps the run going without a number.
        own(12, numbered()),
        own(10, numbered()),
        plain(),
        own(10, Some(descriptor(NumberFormat::Arabic, 5, "", "."))),
        own(10, numbered()),
    ]);
    assert_eq!(labels, ["1.", "2.", "-", "3.", "-", "5.", "6."]);
}

#[test]
fn the_text_around_the_number_and_the_number_format_show() {
    let paragraph = own(
        10,
        Some(descriptor(NumberFormat::LowerRoman, 3, "(", ")\t")),
    );
    let mut resolver =
        ListLabelResolver::with_legacy(None, vec![(0, 10)], Some(Legacy::new(Vec::new())));
    let label = resolver
        .resolve(&paragraph_at(&paragraph, 0))
        .unwrap()
        .unwrap();
    // A tab shows as a space.
    assert_eq!(label.text(), "(iii) ");
    assert_eq!(
        label.kind(),
        ListLabelKind::Numbered {
            number: 3,
            format: NumberFormat::LowerRoman
        }
    );
    assert_eq!(label.arabic_marker(), None);

    let plain_number = own(10, Some(descriptor(NumberFormat::Arabic, 1, "", ". ")));
    let label = resolver
        .resolve(&paragraph_at(&plain_number, 1))
        .unwrap()
        .unwrap();
    // The format changed, but the run keeps the format of its first
    // paragraph, as LibreOffice shows it.
    assert_eq!(label.text(), "(iv) ");
    let mut fresh =
        ListLabelResolver::with_legacy(None, vec![(0, 10)], Some(Legacy::new(Vec::new())));
    let label = fresh
        .resolve(&paragraph_at(&plain_number, 0))
        .unwrap()
        .unwrap();
    assert_eq!(label.text(), "1. ");
    assert_eq!(label.arabic_marker(), Some((1, '.')));
}

fn paragraph_at(spec: &Para, cp: u32) -> Paragraph {
    paragraph(spec, cp)
}

#[test]
fn a_level_without_a_number_shows_its_text_and_a_symbol_is_a_bullet() {
    let symbol_bullet = own(11, Some(descriptor(NumberFormat::None, 1, "\u{f0b7}", "")));
    let dash = own(10, Some(descriptor(NumberFormat::None, 1, "\u{2013}", "")));
    let word = own(10, Some(descriptor(NumberFormat::None, 1, "Note", ":")));
    let mut resolver =
        ListLabelResolver::with_legacy(None, vec![(0, 10)], Some(Legacy::new(Vec::new())));
    let bullet = resolver
        .resolve(&paragraph(&symbol_bullet, 0))
        .unwrap()
        .unwrap();
    assert_eq!(bullet.kind(), ListLabelKind::Bullet);
    // A Symbol font character maps to its byte.
    assert_eq!(bullet.text(), "\u{b7}");
    let mut resolver =
        ListLabelResolver::with_legacy(None, vec![(0, 10)], Some(Legacy::new(Vec::new())));
    let label = resolver.resolve(&paragraph(&dash, 0)).unwrap().unwrap();
    assert_eq!(label.kind(), ListLabelKind::Bullet);
    let mut resolver =
        ListLabelResolver::with_legacy(None, vec![(0, 10)], Some(Legacy::new(Vec::new())));
    let label = resolver.resolve(&paragraph(&word, 0)).unwrap().unwrap();
    assert_eq!(label.kind(), ListLabelKind::Unnumbered);
    assert_eq!(label.text(), "Note:");
}

#[test]
fn outline_levels_take_the_section_outline_numbering() {
    let olst = outline(
        &[
            descriptor(NumberFormat::UpperRoman, 1, "", "."),
            descriptor(NumberFormat::UpperLetter, 1, "", "."),
        ],
        false,
    );
    // The paragraphs' own descriptors are ignored when the section has an
    // outline numbering.
    let garbage = Some(descriptor(NumberFormat::Arabic, 9, "", "\u{0}"));
    let labels = labels_in(
        vec![(0, 1000, Some(&olst))],
        &[
            own(1, garbage.clone()),
            own(2, garbage.clone()),
            own(12, None),
            own(2, garbage.clone()),
            own(1, garbage.clone()),
            own(2, garbage.clone()),
        ],
    );
    assert_eq!(labels, ["I.", "A.", "-", "B.", "II.", "A."]);
    // Without one, the paragraph's own descriptor formats its level.
    let labels = self::labels(&[own(1, garbage.clone()), own(1, garbage)]);
    assert_eq!(labels, ["9", "10"]);
}

#[test]
fn a_level_that_includes_previous_levels_starts_with_their_label() {
    let mut second = descriptor(NumberFormat::Arabic, 1, ".", "");
    second.include_previous_levels = true;
    let mut third = descriptor(NumberFormat::LowerLetter, 1, "", ")");
    third.include_previous_levels = true;
    let olst = outline(
        &[descriptor(NumberFormat::Arabic, 1, "", ""), second, third],
        false,
    );
    let labels = labels_in(
        vec![(0, 1000, Some(&olst))],
        &[
            own(1, None),
            own(2, None),
            own(3, None),
            own(2, None),
            own(1, None),
            own(2, None),
        ],
    );
    assert_eq!(labels, ["1", "1.1", "1.1a)", "1.2", "2", "2.1"]);
}

#[test]
fn a_section_that_restarts_its_outline_numbering_restarts_the_levels() {
    let first = outline(&[descriptor(NumberFormat::Arabic, 1, "", ".")], false);
    let restarting = outline(&[descriptor(NumberFormat::Arabic, 1, "", ".")], true);
    let continuing = outline(&[descriptor(NumberFormat::Arabic, 1, "", ".")], false);
    let paragraphs = [own(1, None), own(1, None), own(1, None)];
    let restarted = labels_in(
        vec![(0, 2, Some(&first)), (2, 1000, Some(&restarting))],
        &paragraphs,
    );
    assert_eq!(restarted, ["1.", "2.", "1."]);
    let continued = labels_in(
        vec![(0, 2, Some(&first)), (2, 1000, Some(&continuing))],
        &paragraphs,
    );
    assert_eq!(continued, ["1.", "2.", "3."]);
}

#[test]
fn outline_numbering_resumes_after_a_numbered_run_but_not_after_bullets() {
    let olst = outline(&[descriptor(NumberFormat::Arabic, 1, "", ".")], false);
    let bullet = Some(descriptor(NumberFormat::None, 1, "\u{f0b7}", ""));
    let labels = labels_in(
        vec![(0, 1000, Some(&olst))],
        &[
            own(1, None),
            own(10, Some(descriptor(NumberFormat::LowerLetter, 1, "", ")"))),
            own(1, None),
            own(11, bullet),
            own(1, None),
        ],
    );
    assert_eq!(labels, ["1.", "a)", "2.", "\u{b7}", "1."]);
}

#[test]
fn style_numbering_continues_through_the_document() {
    let styled = Para {
        style_level: Some(10),
        style_descriptor: numbered(),
        ..Para::default()
    };
    let unnumbered_heading = Para {
        style_level: Some(1),
        ..Para::default()
    };
    let mut sub = descriptor(NumberFormat::Arabic, 1, ".", "");
    sub.include_previous_levels = true;
    let subheading = Para {
        style_level: Some(2),
        style_descriptor: Some(sub),
        ..Para::default()
    };
    let labels = labels(&[
        styled.clone(),
        plain(),
        styled.clone(),
        // A run that starts in a paragraph of a numbered style continues
        // the style's sequence.
        Para {
            level: Some(10),
            descriptor: numbered(),
            ..styled
        },
        // A heading level without a descriptor counts without a label.
        unnumbered_heading.clone(),
        subheading.clone(),
        unnumbered_heading,
        subheading,
    ]);
    assert_eq!(labels, ["1.", "-", "2.", "3.", "-", "1.1", "-", "2.1"]);
}

#[test]
fn a_table_column_numbers_down_unless_the_numbering_runs_across() {
    let cell = |level: Option<u8>, across: bool| {
        let mut descriptor = descriptor(NumberFormat::Arabic, 1, "", ".");
        descriptor.number_across_cells = across;
        Para {
            level,
            descriptor: level.map(|_| descriptor),
            in_table: true,
            cell_end: true,
            ..Para::default()
        }
    };
    let row_end = Para {
        in_table: true,
        row_end: true,
        ..Para::default()
    };
    let down = labels(&[
        cell(Some(10), false),
        cell(None, false),
        row_end.clone(),
        cell(Some(10), false),
        cell(Some(10), false),
        row_end.clone(),
    ]);
    assert_eq!(down, ["1.", "-", "-", "2.", "1.", "-"]);
    let across = labels(&[
        cell(Some(10), true),
        cell(Some(10), true),
        row_end.clone(),
        cell(Some(10), true),
        row_end,
    ]);
    assert_eq!(across, ["1.", "2.", "-", "3.", "-"]);
}

#[test]
fn every_story_keeps_its_own_counters_and_failures_are_typed() {
    let mut resolver =
        ListLabelResolver::with_legacy(None, vec![(0, 3), (3, 10)], Some(Legacy::new(Vec::new())));
    let numbered_paragraph = own(10, numbered());
    let first = resolver
        .resolve(&paragraph(&numbered_paragraph, 0))
        .unwrap()
        .unwrap();
    let second = resolver
        .resolve(&paragraph(&numbered_paragraph, 1))
        .unwrap()
        .unwrap();
    let other_story = resolver
        .resolve(&paragraph(&numbered_paragraph, 3))
        .unwrap()
        .unwrap();
    assert_eq!(
        [first.text(), second.text(), other_story.text()],
        ["1.", "2.", "1."]
    );
    assert_eq!(
        resolver
            .resolve(&paragraph(&own(1, None), 4))
            .unwrap()
            .unwrap()
            .text(),
        "1."
    );
    assert_eq!(
        resolver.resolve(&paragraph(
            &own(
                10,
                Some(descriptor(NumberFormat::JapaneseCounting, 1, "", ""))
            ),
            5
        )),
        Err(ListLabelError::UnsupportedFormat {
            format: NumberFormat::JapaneseCounting
        })
    );
}

#[test]
fn a_paragraph_without_its_own_descriptor_takes_its_style_one() {
    let styled_level = |level: u8, style_level: u8, format: NumberFormat| Para {
        level: Some(level),
        style_level: Some(style_level),
        style_descriptor: Some(descriptor(format, 1, "", ".")),
        ..Para::default()
    };
    let by_style = |style_level: u8, format: NumberFormat| Para {
        style_level: Some(style_level),
        style_descriptor: Some(descriptor(format, 1, "", ".")),
        ..Para::default()
    };
    let labels = labels(&[
        styled_level(10, 12, NumberFormat::LowerLetter),
        styled_level(10, 12, NumberFormat::LowerLetter),
        plain(),
        // The style sequence shows each style's own format.
        by_style(10, NumberFormat::UpperRoman),
        by_style(10, NumberFormat::Arabic),
    ]);
    assert_eq!(labels, ["a.", "b.", "-", "I.", "2."]);
}

#[test]
fn descriptor_discovery_rolls_back_failed_labels_like_projection() {
    let mut discovery = Legacy::new(Vec::new());
    discovery.start_discovery();
    let mut projection = Legacy::new(Vec::new());
    let roman = descriptor(NumberFormat::UpperRoman, 1, "", ".");
    let unsupported = descriptor(NumberFormat::JapaneseCounting, 1, "", "");
    let mut discovery_repairs = crate::ToleranceReport::default();
    let mut projection_repairs = crate::ToleranceReport::default();
    for (cp, spec) in [
        own(10, Some(unsupported.clone())),
        own(10, None),
        own(10, Some(unsupported)),
        own(10, Some(roman.clone())),
    ]
    .iter()
    .enumerate()
    {
        let p = paragraph(spec, cp as u32);
        let expected = projection.resolve(&p, false, &mut projection_repairs);
        assert_eq!(expected.is_err(), matches!(cp, 0 | 2));
        assert_eq!(
            discovery.resolve(&p, false, &mut discovery_repairs),
            expected
        );
    }
    assert_eq!(discovery_repairs, projection_repairs);
    assert_eq!(
        discovery.finish_discovery(),
        [(1, roman)].into_iter().collect()
    );
}

#[test]
fn a_label_that_cannot_be_built_leaves_the_run_as_it_was() {
    let japanese = own(
        10,
        Some(descriptor(NumberFormat::JapaneseCounting, 1, "", "")),
    );
    let labels = labels(&[
        own(10, numbered()),
        // An outline level starts its own run with the default format.
        own(1, None),
        own(10, numbered()),
        own(10, numbered()),
    ]);
    assert_eq!(labels, ["1.", "1.", "1.", "2."]);
    let mut resolver =
        ListLabelResolver::with_legacy(None, vec![(0, 10)], Some(Legacy::new(Vec::new())));
    assert!(resolver.resolve(&paragraph(&japanese, 0)).is_err());
    let next = resolver
        .resolve(&paragraph(&own(10, numbered()), 1))
        .unwrap()
        .unwrap();
    // The failed paragraph started no run and defined no format.
    assert_eq!(next.text(), "1.");
}

#[test]
fn the_bullet_format_shows_the_text_alone_like_no_number() {
    let labels = labels(&[
        own(
            11,
            Some(descriptor(NumberFormat::Bullet, 1, "\u{f0a7}", "")),
        ),
        own(
            11,
            Some(descriptor(NumberFormat::Bullet, 1, "\u{f0a7}", "")),
        ),
    ]);
    assert_eq!(labels, ["\u{a7}", "\u{a7}"]);
}

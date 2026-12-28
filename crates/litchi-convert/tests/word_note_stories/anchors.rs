//! A note's kind and text belong to the precise place where its mark was written.

use super::*;
use NoteKind::{Endnote, Footnote};
use std::collections::BTreeMap;

fn reference(doc: &mut Document, kind: NoteKind, label: &str) -> Inline {
    let notes = if kind == Footnote {
        &mut doc.footnotes
    } else {
        &mut doc.endnotes
    };
    let index = notes.len();
    notes.push(Note {
        blocks: vec![paragraph(vec![
            Inline::NoteMark {
                kind,
                props: Default::default(),
            },
            text(label),
        ])],
    });
    Inline::NoteReference {
        kind,
        index,
        props: Default::default(),
    }
}

fn anchors(doc: &Document) -> BTreeMap<String, (NoteKind, String)> {
    fn collect(doc: &Document, blocks: &[Block], out: &mut BTreeMap<String, (NoteKind, String)>) {
        for b in blocks {
            match b {
                Block::Table(t) => {
                    for c in t.rows.iter().flat_map(|r| &r.cells) {
                        collect(doc, &c.blocks, out);
                    }
                },
                Block::Paragraph(p) => {
                    let mut host = String::new();
                    for item in &p.inlines {
                        match item {
                            Inline::Text { text, .. } => host.push_str(text),
                            Inline::NoteReference { kind, index, .. } => {
                                let n = if *kind == Footnote {
                                    &doc.footnotes[*index]
                                } else {
                                    &doc.endnotes[*index]
                                };
                                let Block::Paragraph(body) = &n.blocks[0] else {
                                    unreachable!()
                                };
                                let label = body
                                    .inlines
                                    .iter()
                                    .filter_map(|i| match i {
                                        Inline::Text { text, .. } => Some(text.as_str()),
                                        _ => None,
                                    })
                                    .collect();
                                assert_eq!(out.insert(label, (*kind, host.clone())), None);
                            },
                            _ => {},
                        }
                    }
                },
            }
        }
    }
    let mut result = BTreeMap::new();
    collect(doc, &doc.body, &mut result);
    result
}

fn check(doc: &Document) {
    let result = convert(&docx(doc), FileFormat::Doc, &Options::new()).unwrap();
    assert_eq!(
        result
            .report
            .findings_in(litchi_convert::Category::Text)
            .count(),
        0,
        "{:?}",
        result.report.findings()
    );
    let bytes = result.output;
    let back = readback(&bytes);
    assert_eq!(anchors(&back), anchors(doc));
}

#[test]
fn following_reference_uses_the_emitted_position_even_after_nested_cells() {
    for kind in [Footnote, Endnote] {
        let mut doc = Document::default();
        let inner = paragraph(vec![text("Inner"), reference(&mut doc, kind, "one")]);
        doc.body = vec![
            table(vec![vec![
                paragraph(vec![text("Before")]),
                table(vec![vec![inner]]),
            ]]),
            paragraph(vec![text("Abc")]),
            paragraph(vec![text("X"), reference(&mut doc, kind, "two")]),
        ];
        check(&doc);
    }
}

#[test]
fn nested_and_surrounding_references_keep_their_own_bodies() {
    for kind in [Footnote, Endnote] {
        let mut doc = Document::default();
        let inner = paragraph(vec![text("Inner"), reference(&mut doc, Footnote, "Small")]);
        let after = paragraph(vec![text("After"), reference(&mut doc, kind, "Red")]);
        doc.body = vec![table(vec![vec![table(vec![vec![inner]]), after]])];
        check(&doc);
    }
}

fn random(seed: &mut u32) -> u32 {
    *seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
    *seed
}

fn host(doc: &mut Document, seed: &mut u32) -> Block {
    let mut items = Vec::new();
    for _ in 0..1 + random(seed) % 3 {
        let label = random(seed).to_string();
        items.push(text(&format!("😀{label}")));
        let kind = if random(seed) & 0x8000 == 0 {
            Footnote
        } else {
            Endnote
        };
        items.push(reference(doc, kind, &label));
    }
    paragraph(items)
}

fn nested(doc: &mut Document, seed: &mut u32, depth: usize) -> Block {
    let mut cells = Vec::new();
    for i in 0..1 + random(seed) % 2 {
        let mut blocks = vec![host(doc, seed), paragraph(vec![])];
        if depth > 1 && i == 0 {
            blocks.push(nested(doc, seed, depth - 1));
            blocks.push(host(doc, seed));
            if random(seed) % 3 == 0 {
                blocks.push(nested(doc, seed, 1));
            }
        }
        blocks.push(host(doc, seed));
        cells.push(blocks);
    }
    table(cells)
}

#[test]
fn generated_hosts_keep_each_inline_reference_through_four_table_levels() {
    let mut seed = 1234;
    for depth in 1..=4 {
        for _ in 0..4 {
            let mut doc = Document::default();
            doc.body = vec![
                host(&mut doc, &mut seed),
                nested(&mut doc, &mut seed, depth),
                paragraph(vec![]),
                host(&mut doc, &mut seed),
                nested(&mut doc, &mut seed, 1),
                paragraph(vec![]),
                host(&mut doc, &mut seed),
            ];
            check(&doc);
        }
    }
}

#[test]
fn truncated_nested_row_names_the_note_it_cannot_place() {
    use litchi_convert::{Category, Location, Story};
    let mut doc = Document::default();
    let missing = paragraph(vec![
        text("Overflow"),
        reference(&mut doc, Footnote, "missing"),
    ]);
    let mut cells = vec![vec![paragraph(vec![])]; 63];
    cells.push(vec![missing]);
    let kept = paragraph(vec![text("Later"), reference(&mut doc, Footnote, "kept")]);
    let mut wide = table(cells);
    if let Block::Table(t) = &mut wide {
        t.grid.fill(120);
    }
    doc.body = vec![table(vec![vec![wide]]), kept];
    let result = convert(&docx(&doc), FileFormat::Doc, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings_in(Category::FootnotesEndnotes)
            .any(|f| f.location
                == Location::Note {
                    story: Story::Footnote,
                    index: 0
                })
    );
    let actual = anchors(&readback(&result.output));
    assert_eq!(actual.len(), 1);
    assert_eq!(actual["kept"], (Footnote, "Later".into()));
}

#[test]
fn cell_terminators_keep_the_host_mark_separate_from_every_reference() {
    use litchi_docx::compose::RunProps;
    let red = litchi_core::RGBColor::new(255, 0, 0);
    let mut doc = Document::default();
    let mut cells = Vec::new();
    for kind in [Footnote, Endnote] {
        for multiple in [false, true] {
            for last in [false, true] {
                let mut inlines = vec![text("Host"), reference(&mut doc, kind, "one")];
                if multiple {
                    inlines.push(reference(&mut doc, kind, "two"));
                }
                if multiple && last {
                    inlines.push(text("tail"));
                }
                let mut blocks = vec![Block::Paragraph(Paragraph {
                    inlines,
                    mark: RunProps {
                        size: Some(34),
                        italic: Some(true),
                        color: Some(Some(red)),
                        ..Default::default()
                    },
                    ..Default::default()
                })];
                if !last {
                    blocks.push(paragraph(vec![text("Inside")]));
                }
                cells.push(blocks);
            }
        }
    }
    doc.body.push(table(cells));
    let bytes = convert(&docx(&doc), FileFormat::Doc, &Options::new())
        .unwrap()
        .output;
    let back = readback(&bytes);
    let Block::Table(t) = &back.body[0] else {
        panic!("missing host table")
    };
    assert_eq!(t.rows[0].cells.len(), 8);
    for (index, cell) in t.rows[0].cells.iter().enumerate() {
        let Block::Paragraph(host) = &cell.blocks[0] else {
            unreachable!()
        };
        assert_eq!(
            (host.mark.size, host.mark.italic, host.mark.color),
            (Some(34), Some(true), Some(Some(red))),
            "cell {index}"
        );
        for inline in &host.inlines {
            if let Inline::NoteReference { props, .. } = inline {
                assert_ne!(props.size, Some(34));
            }
        }
        if let Some(Block::Paragraph(next)) = cell.blocks.get(1) {
            assert_ne!(next.mark.size, Some(34));
        }
    }
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_note_glyphs_keep_their_fonts_and_surrounding_text() {
    for kind in [Footnote, Endnote] {
        let mut doc = Document::default();
        let anchor = reference(&mut doc, kind, "ordinary");
        doc.body.push(paragraph(vec![text("Host"), anchor]));
        let note = doc
            .footnotes
            .iter_mut()
            .chain(&mut doc.endnotes)
            .next()
            .unwrap();
        let Block::Paragraph(p) = &mut note.blocks[0] else {
            unreachable!()
        };
        for font in ["Symbol", "Wingdings"] {
            p.inlines.push(Inline::Symbol {
                font: font.into(),
                character: 0xf061,
                props: Default::default(),
            });
            p.inlines.push(text("after\u{f061}"));
        }
        let rtf = convert(
            &docx(&doc),
            FileFormat::Rtf,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap()
        .output;
        let back = readback(&rtf);
        let n = back.footnotes.iter().chain(&back.endnotes).next().unwrap();
        let Block::Paragraph(p) = &n.blocks[0] else {
            unreachable!()
        };
        let mut fonts = Vec::new();
        for item in &p.inlines {
            match item {
                Inline::Symbol {
                    character: 0xf061,
                    font,
                    ..
                } => fonts.push(font.as_str()),
                Inline::Text { text, props } => {
                    for _ in text.matches('\u{f061}') {
                        fonts.push(props.fonts.high_ansi.as_deref().unwrap_or_default());
                    }
                },
                _ => {},
            }
        }
        assert_eq!(
            fonts,
            ["Symbol", "Times New Roman", "Wingdings", "Times New Roman"]
        );
    }
}

#[cfg(feature = "rtf")]
#[test]
fn retained_note_fonts_do_not_hide_other_unmapped_formatting() {
    let source = |extra: &str| {
        format!(
            r#"{{\rtf1\ansi{{\fonttbl{{\f0 Times New Roman;}}{{\f1 Symbol;}}}}\ftnbj Host{{\footnote \f0 First{{\f1{extra} \u-3999?}}last}}}}"#
        )
    };
    // Rendering support is checked separately from retained run properties.
    for (extra, lost) in [("", false), (r"\b", true)] {
        let input = source(extra);
        let result = convert(input.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
        assert_eq!(
            result
                .report
                .findings_in(litchi_convert::Category::CharacterFormatting)
                .any(|f| f.reason == litchi_convert::Reason::NotYetSupported),
            lost
        );
    }
}

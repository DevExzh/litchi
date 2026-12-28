//! Note texts are delimited by both their paragraphs and their host references.
#![cfg(feature = "word")]

#[path = "word_note_stories/anchors.rs"]
mod anchors;
#[path = "word_note_stories/losses.rs"]
mod losses;

use litchi_convert::{FileFormat, OnLoss, Options, convert};
use litchi_docx::compose::{self, Alignment, Block, Document, Inline, Note, NoteKind, Paragraph};

fn paragraph(inlines: Vec<Inline>) -> Block {
    Block::Paragraph(Paragraph {
        inlines,
        ..Default::default()
    })
}

fn text(value: &str) -> Inline {
    Inline::Text {
        text: value.into(),
        props: Default::default(),
    }
}

fn notes(kind: NoteKind, bodies: &[&[&str]]) -> Document {
    let mut model = Document::default();
    let notes = match kind {
        NoteKind::Footnote => &mut model.footnotes,
        NoteKind::Endnote => &mut model.endnotes,
    };
    for (index, body) in bodies.iter().enumerate() {
        model.body.push(paragraph(vec![
            text("Host"),
            Inline::NoteReference {
                kind,
                index,
                props: Default::default(),
            },
        ]));
        let mut blocks = Vec::new();
        for (i, value) in body.iter().enumerate() {
            let mut inlines = Vec::new();
            if i == 0 {
                inlines.push(Inline::NoteMark {
                    kind,
                    props: Default::default(),
                });
            }
            if !value.is_empty() {
                inlines.push(text(value));
            }
            blocks.push(paragraph(inlines));
        }
        notes.push(Note { blocks });
    }
    model
}

fn docx(model: &Document) -> Vec<u8> {
    compose::write(model).unwrap().package.to_bytes().unwrap()
}

fn readback(bytes: &[u8]) -> Document {
    let output = convert(bytes, FileFormat::Docx, &Options::new())
        .unwrap()
        .output;
    compose::read(&litchi_docx::Package::from_bytes(&output).unwrap())
        .unwrap()
        .0
}

fn bodies(model: &Document) -> Vec<Vec<String>> {
    model
        .footnotes
        .iter()
        .chain(&model.endnotes)
        .map(|n| {
            n.blocks
                .iter()
                .map(|b| {
                    let Block::Paragraph(p) = b else {
                        panic!("unexpected table")
                    };
                    p.inlines
                        .iter()
                        .filter_map(|i| match i {
                            Inline::Text { text, .. } => Some(text.as_str()),
                            Inline::Symbol {
                                character: 0xf061, ..
                            } => Some("\u{f061}"),
                            _ => None,
                        })
                        .collect()
                })
                .collect()
        })
        .collect()
}

#[test]
fn note_paragraphs_and_empty_paragraphs_survive_between_references() {
    for kind in [NoteKind::Footnote, NoteKind::Endnote] {
        let model = notes(
            kind,
            &[
                &["one"],
                &["First", "Second"],
                &["", "middle", ""],
                &["A", "", "", "B"],
            ],
        );
        let source = docx(&model);
        for target in [
            FileFormat::Doc,
            #[cfg(feature = "odt")]
            FileFormat::Odt,
            #[cfg(feature = "rtf")]
            FileFormat::Rtf,
        ] {
            let result = convert(&source, target, &Options::new().on_loss(OnLoss::Fail)).unwrap();
            assert_eq!(
                bodies(&readback(&result.output)),
                bodies(&model),
                "{target:?} {kind:?}"
            );
        }
    }
}

#[test]
fn doc_note_paragraphs_have_their_own_formatting() {
    let mut model = notes(NoteKind::Endnote, &[&["first", "second"]]);
    for (i, block) in model.endnotes[0].blocks.iter_mut().enumerate() {
        let Block::Paragraph(p) = block else {
            unreachable!()
        };
        p.props.alignment = Some([Alignment::Center, Alignment::Right][i]);
        p.props.indent_left = Some([200, 450][i]);
    }
    let doc = convert(
        &docx(&model),
        FileFormat::Doc,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    let back = readback(&doc.output);
    for (i, block) in back.endnotes[0].blocks.iter().enumerate() {
        let Block::Paragraph(p) = block else {
            unreachable!()
        };
        assert_eq!(
            p.props.alignment,
            Some([Alignment::Center, Alignment::Right][i])
        );
        assert_eq!(p.props.indent_left, Some([200, 450][i]));
    }
    assert_eq!(bodies(&back), bodies(&model));
}

fn table(cells: Vec<Vec<Block>>) -> Block {
    use compose::{Cell, Row, Table};
    Block::Table(Table {
        grid: vec![1800; cells.len()],
        rows: vec![Row {
            cells: cells
                .into_iter()
                .map(|blocks| Cell {
                    blocks,
                    ..Default::default()
                })
                .collect(),
            ..Default::default()
        }],
        ..Default::default()
    })
}

#[test]
fn notes_in_cells_and_in_the_following_paragraph_stay_with_their_hosts() {
    for kind in [NoteKind::Footnote, NoteKind::Endnote] {
        let mut model = notes(kind, &[&["one", "two"], &["three"], &["four", "", "five"]]);
        let following = model.body.pop().unwrap();
        let cells = model.body.drain(..).map(|b| vec![b]).collect();
        model.body = vec![table(cells), following];
        for target in [
            FileFormat::Doc,
            #[cfg(feature = "odt")]
            FileFormat::Odt,
            #[cfg(feature = "rtf")]
            FileFormat::Rtf,
        ] {
            let result = convert(&docx(&model), target, &Options::new()).unwrap();
            let back = readback(&result.output);
            assert_eq!(
                bodies(&back),
                bodies(&model),
                "{target:?} {kind:?} {:?}",
                result.report.findings()
            );
            if target == FileFormat::Rtf {
                // RTF stores the notes inside the cells. Its flat input model
                // only knows how much body text preceded each reference.
                let rtf = std::str::from_utf8(&result.output).unwrap();
                assert_eq!(
                    rtf.split_once(r"\row ")
                        .unwrap()
                        .0
                        .matches(r"{\footnote")
                        .count(),
                    2
                );
                continue;
            }
            let Block::Table(t) = &back.body[0] else {
                panic!("missing table")
            };
            for (index, c) in t.rows[0].cells.iter().enumerate() {
                let Block::Paragraph(p) = &c.blocks[0] else {
                    unreachable!()
                };
                assert!(p.inlines.iter().any(|item| matches!(item, Inline::NoteReference { index: i, kind: k, .. } if (*i,*k) == (index,kind))), "{target:?} {kind:?} {index}");
            }
        }
    }
}

#[test]
fn compare_notes_in_reference_order_and_name_each_unreferenced_definition() {
    use litchi_convert::{Category, Location, Story};
    for (kind, story) in [
        (NoteKind::Footnote, Story::Footnote),
        (NoteKind::Endnote, Story::Endnote),
    ] {
        let mut model = notes(kind, &[&["First"], &["Second"]]);
        model.body.reverse();
        let source = docx(&model);
        model.body.pop();
        let orphan = docx(&model);
        for target in [
            FileFormat::Doc,
            #[cfg(feature = "odt")]
            FileFormat::Odt,
            #[cfg(feature = "rtf")]
            FileFormat::Rtf,
        ] {
            let strict = Options::new().on_loss(OnLoss::Fail);
            let result = convert(&source, target, &strict).unwrap();
            assert_eq!(
                bodies(&readback(&result.output)),
                [["Second"], ["First"]],
                "{target:?} {kind:?}"
            );
            let result = convert(&orphan, target, &Options::new()).unwrap();
            assert!(
                result
                    .report
                    .findings_in(Category::FootnotesEndnotes)
                    .any(|f| f.location == Location::Note { story, index: 0 }),
                "{target:?} {kind:?} {:?}",
                result.report.findings()
            );
            assert_eq!(result.report.findings_in(Category::Text).count(), 0);
            assert!(convert(&orphan, target, &strict).is_err());
        }
    }
}

#[test]
fn doc_symbols_in_every_story_are_distinct_from_literal_parentheses() {
    use litchi_convert::Category;
    use litchi_docx::compose::{Comment, Section};
    let symbol = Inline::Symbol {
        font: "Symbol".to_string(),
        character: 0xf061,
        props: Default::default(),
    };
    let line = paragraph(vec![text("Greek("), symbol, text("letter")]);
    let mut model = notes(NoteKind::Footnote, &[&["start"]]);
    model.footnotes[0].blocks.push(line.clone());
    let mut second = notes(NoteKind::Endnote, &[&["start"]]);
    second.endnotes[0].blocks.push(line.clone());
    model.endnotes = second.endnotes;
    model.body.extend(second.body);
    model.body.push(line.clone());
    let mut section = Section {
        end: model.body.len(),
        props: Default::default(),
        headers: Default::default(),
        footers: Default::default(),
    };
    section.headers.default = Some(vec![line.clone()]);
    section.footers.default = Some(vec![line.clone()]);
    model.sections.push(section);
    let doc = convert(
        &docx(&model),
        FileFormat::Doc,
        &Options::new().on_loss(OnLoss::Fail),
    )
    .unwrap();
    let back = readback(&doc.output);
    for blocks in [
        &back.footnotes[0].blocks,
        &back.endnotes[0].blocks,
        &back.body,
        back.sections[0].headers.default.as_ref().unwrap(),
        back.sections[0].footers.default.as_ref().unwrap(),
    ] {
        let Block::Paragraph(p) = blocks.last().unwrap() else {
            unreachable!()
        };
        assert!(p.inlines.iter().any(
            |i| matches!(i, Inline::Symbol { character: 0xf061, font, .. } if font == "Symbol")
        ));
    }
    model.comments.push(Comment {
        blocks: vec![line],
        ..Default::default()
    });
    model.body.push(paragraph(vec![
        text("C"),
        Inline::CommentReference {
            index: 0,
            props: Default::default(),
        },
    ]));
    model.sections[0].end = model.body.len();
    let doc = convert(&docx(&model), FileFormat::Doc, &Options::new()).unwrap();
    assert_eq!(doc.report.findings_in(Category::Text).count(), 0);
    let back = convert(&doc.output, FileFormat::Docx, &Options::new()).unwrap();
    assert_eq!(back.report.findings_in(Category::Text).count(), 0);
}

#[cfg(all(feature = "rtf", feature = "odt"))]
#[test]
fn every_word_route_preserves_note_boundaries_and_symbols() {
    for kind in [NoteKind::Footnote, NoteKind::Endnote] {
        let mut model = notes(
            kind,
            &[
                &["one"],
                &["First", "Second"],
                &["", "middle", ""],
                &["A", "", "", "B"],
            ],
        );
        let note = model
            .footnotes
            .iter_mut()
            .chain(&mut model.endnotes)
            .next()
            .unwrap();
        let Block::Paragraph(first) = &mut note.blocks[0] else {
            unreachable!()
        };
        first.inlines.push(Inline::Symbol {
            font: "Symbol".into(),
            character: 0xf061,
            props: Default::default(),
        });
        let input = docx(&model);
        let formats = [
            FileFormat::Docx,
            FileFormat::Doc,
            FileFormat::Rtf,
            FileFormat::Odt,
        ];
        for source in formats {
            let bytes = if source == FileFormat::Docx {
                input.clone()
            } else {
                convert(&input, source, &Options::new()).unwrap().output
            };
            for target in formats {
                if source == target {
                    continue;
                }
                let out = convert(&bytes, target, &Options::new()).unwrap();
                let back = if target == FileFormat::Docx {
                    compose::read(&litchi_docx::Package::from_bytes(&out.output).unwrap())
                        .unwrap()
                        .0
                } else {
                    readback(&out.output)
                };
                assert_eq!(
                    bodies(&back),
                    bodies(&model),
                    "{source:?} -> {target:?} {kind:?}"
                );
                assert_eq!(
                    out.report
                        .findings_in(litchi_convert::Category::Text)
                        .count(),
                    0,
                    "{source:?} -> {target:?} {kind:?} {:?}",
                    out.report.findings()
                );
                let strict = convert(&bytes, target, &Options::new().on_loss(OnLoss::Fail));
                assert_eq!(
                    strict.is_ok(),
                    out.report.is_lossless(),
                    "{source:?} -> {target:?} {kind:?}"
                );
            }
        }
    }
}
#[cfg(feature = "rtf")]
#[test]
fn rtf_cell_references_name_the_placement_approximation() {
    use litchi_convert::{Category, Location, Reason, Story};
    let mut doc = notes(NoteKind::Footnote, &[&["one", "two"]]);
    doc.body = vec![table(vec![doc.body])];
    let rtf = convert(&docx(&doc), FileFormat::Rtf, &Options::new())
        .unwrap()
        .output;
    let back = convert(&rtf, FileFormat::Docx, &Options::new()).unwrap();
    assert!(
        back.report
            .findings_in(Category::FootnotesEndnotes)
            .any(|f| f.location
                == Location::Note {
                    story: Story::Footnote,
                    index: 0
                }
                && f.reason == Reason::Approximated)
    );
    assert!(
        convert(
            &rtf,
            FileFormat::Docx,
            &Options::new().on_loss(OnLoss::Fail)
        )
        .is_err()
    );
}

#[cfg(feature = "rtf")]
#[test]
fn flattening_a_note_table_keeps_each_cell_separate() {
    use litchi_convert::{Category, Reason};
    let mut model = notes(NoteKind::Footnote, &[&["start"]]);
    model.footnotes[0].blocks.extend([
        table(vec![
            vec![paragraph(vec![text("first")])],
            vec![paragraph(vec![text("second")])],
        ]),
        paragraph(vec![text("after")]),
    ]);
    for target in [FileFormat::Doc, FileFormat::Rtf] {
        let source = docx(&model);
        let out = convert(&source, target, &Options::new()).unwrap();
        assert!(
            out.report
                .findings_in(Category::Tables)
                .any(|f| f.reason == Reason::FlattenedToText)
        );
        assert_eq!(
            bodies(&readback(&out.output)),
            [["start", "first", "second", "after"]]
        );
        assert_eq!(out.report.findings_in(Category::Text).count(), 0);
        assert!(convert(&source, target, &Options::new().on_loss(OnLoss::Fail)).is_err());
    }
}

#[test]
fn structural_doc_marks_do_not_count_as_lost_text() {
    for (path, target) in [
        (
            "microsoft-office/word/word-visual-objects.docx",
            FileFormat::Doc,
        ),
        (
            "microsoft-office/word/word-tables-layout.docx",
            FileFormat::Doc,
        ),
        ("ole/doc/tdf71749_with_footnote.doc", FileFormat::Docx),
        (
            "libreoffice-core/sw/qa/writerfilter/dmapper/data/alt-chunk-header.docx",
            FileFormat::Doc,
        ),
    ] {
        let input = std::fs::read(format!("../../test-data/{path}")).unwrap();
        let result = convert(&input, target, &Options::new()).unwrap();
        assert_eq!(
            result
                .report
                .findings_in(litchi_convert::Category::Text)
                .count(),
            0,
            "{path}"
        );
    }
}

#[test]
fn joined_section_text_is_a_real_boundary_loss() {
    let input = std::fs::read("../../test-data/word/defaults/inherited.doc").unwrap();
    let result = convert(&input, FileFormat::Docx, &Options::new()).unwrap();
    // This source has a section break between "First" and "Second".
    let model = compose::read(&litchi_docx::Package::from_bytes(&result.output).unwrap())
        .unwrap()
        .0;
    let joined = model.body.iter().any(|block| matches!(block,
        Block::Paragraph(p) if p.inlines.iter().any(|i| matches!(i,Inline::Text { text, .. } if text.contains("FirstSecond")))
    ));
    if joined {
        assert!(
            result
                .report
                .findings_in(litchi_convert::Category::Text)
                .next()
                .is_some()
        );
    }
}

//! Note texts are delimited by both their paragraphs and their host references.
#![cfg(feature = "word")]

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

//! Word keeps the host reference and the number in the note in different stories.
#![cfg(feature = "word")]

use litchi_convert::{FileFormat, Options, convert};
use litchi_doc::body_text::Story;

#[test]
fn doc_note_marks_take_their_own_styles_and_sizes() {
    for (source, story) in [
        ("word-layout-extensions", Story::Footnote),
        ("word-tables-layout", Story::Endnote),
    ] {
        let input = std::fs::read(format!(
            "../../test-data/microsoft-office/word/{source}.docx"
        ))
        .unwrap();
        let bytes = convert(&input, FileFormat::Doc, &Options::new())
            .unwrap()
            .output;
        let doc = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
        for (part, size) in [(Story::Main, 24), (story, 20)] {
            let mark = doc
                .story_paragraphs(part)
                .unwrap()
                .iter()
                .flat_map(|p| p.runs().unwrap())
                .find(|r| r.text().unwrap().contains('\u{2}'))
                .expect("automatic note mark");
            assert!(mark.is_superscript(), "{source} {part:?}");
            assert_eq!(mark.font_size(), Some(size), "{source} {part:?}");
        }
    }
}

#[test]
#[cfg(feature = "rtf")]
fn rtf_uses_footnotes_by_default_and_marks_endnotes_as_alternate() {
    for (source, alternate) in [
        ("word-layout-extensions", false),
        ("word-tables-layout", true),
    ] {
        let input = std::fs::read(format!(
            "../../test-data/microsoft-office/word/{source}.docx"
        ))
        .unwrap();
        let rtf = String::from_utf8(
            convert(&input, FileFormat::Rtf, &Options::new())
                .unwrap()
                .output,
        )
        .unwrap();
        let (before, after) = rtf.split_once(r"\chftn{\footnote").unwrap();
        assert!(before.contains(r"\ftnbj"));
        assert_eq!(after.starts_with(r"\ftnalt"), alternate);
    }
}

#[test]
#[cfg(feature = "rtf")]
fn bottom_of_page_footnotes_round_trip_in_strict_mode() {
    use litchi_convert::{OnLoss, Reason};
    let strict = Options::new().on_loss(OnLoss::Fail);
    let input = br"{\rtf1\ansi\ftnbj Body{\super\chftn}{\footnote\pard\plain {\super\chftn}Note}}";
    let output = convert(input, FileFormat::Odt, &strict).unwrap();
    let implicit = convert(
        br"{\rtf1\ansi Body{\super\chftn}{\footnote\pard\plain {\super\chftn}Note}}",
        FileFormat::Odt,
        &strict,
    )
    .unwrap();
    assert_eq!(output.output, implicit.output);
    let styled = br"{\rtf1\ansi{\stylesheet{\*\cs1\additive\super footnote reference;}}\ftnbj Body{\cs1\super\chftn}{\footnote\pard\plain {\cs1\super\chftn}Note}}";
    convert(styled, FileFormat::Odt, &strict).unwrap();
    let other = br"{\rtf1\ansi\ftnbj\ftnstart3 Body{\footnote Note}}";
    let result = convert(other, FileFormat::Odt, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings()
            .iter()
            .any(|f| f.reason == Reason::NotYetSupported)
    );
    assert!(convert(other, FileFormat::Odt, &strict).is_err());
}

#[test]
#[cfg(feature = "rtf")]
fn direct_footnote_sizes_need_the_note_kind_declaration_in_word() {
    use litchi_docx::compose::{
        Block, Document, Inline, Note, NoteKind, Paragraph, RunProps, VerticalAlign, write,
    };
    let props = |size| RunProps {
        size: Some(size),
        vertical: Some(VerticalAlign::Superscript),
        ..Default::default()
    };
    let kind = NoteKind::Footnote;
    let doc = Document {
        body: vec![Block::Paragraph(Paragraph {
            inlines: vec![Inline::NoteReference {
                kind,
                index: 0,
                props: props(34),
            }],
            ..Default::default()
        })],
        footnotes: vec![Note {
            blocks: vec![Block::Paragraph(Paragraph {
                inlines: vec![
                    Inline::NoteMark {
                        kind,
                        props: props(18),
                    },
                    Inline::Text {
                        text: "Note".into(),
                        props: RunProps::default(),
                    },
                ],
                ..Default::default()
            })],
        }],
        ..Default::default()
    };
    let source = write(&doc).unwrap().package.to_bytes().unwrap();
    let rtf = String::from_utf8(
        convert(&source, FileFormat::Rtf, &Options::new())
            .unwrap()
            .output,
    )
    .unwrap();
    assert!(
        convert(
            br"{\rtf1\ansi\ftnbj\fet1 Body{\footnote note}}",
            FileFormat::Odt,
            &Options::new().on_loss(litchi_convert::OnLoss::Fail)
        )
        .is_err()
    );
    assert!(rtf.contains(r"\ftnbj\fet0"), "{rtf}");
    for size in [34, 18] {
        assert!(rtf.contains(&format!(r"\fs{size}\super \chftn")), "{rtf}");
    }
    convert(
        rtf.as_bytes(),
        FileFormat::Odt,
        &Options::new().on_loss(litchi_convert::OnLoss::Fail),
    )
    .unwrap();
}

#[test]
fn doc_round_trip_separates_citations_numbers_and_paragraph_marks() {
    use litchi_docx::compose::{
        self, Block, Document, Inline, Note, NoteKind, Paragraph, RunProps, VerticalAlign,
    };
    let mut doc = Document::default();
    let props = |size, bold, vertical| RunProps {
        size: Some(size),
        bold: Some(bold),
        vertical: Some(vertical),
        ..Default::default()
    };
    for i in 0..96 {
        let (kind, notes) = if i % 2 == 0 {
            (NoteKind::Footnote, &mut doc.footnotes)
        } else {
            (NoteKind::Endnote, &mut doc.endnotes)
        };
        doc.body.push(Block::Paragraph(Paragraph {
            mark: props(
                20 + i % 3 * 2,
                i % 7 == 1,
                if i % 5 == 1 {
                    VerticalAlign::Subscript
                } else {
                    VerticalAlign::Baseline
                },
            ),
            inlines: vec![
                Inline::Text {
                    text: "Body".into(),
                    props: RunProps::default(),
                },
                Inline::NoteReference {
                    kind,
                    index: notes.len(),
                    props: props(26, i % 4 < 2, VerticalAlign::Superscript),
                },
            ],
            ..Default::default()
        }));
        notes.push(Note {
            blocks: vec![Block::Paragraph(Paragraph {
                inlines: vec![
                    Inline::NoteMark {
                        kind,
                        props: props(18, i % 3 == 0, VerticalAlign::Superscript),
                    },
                    Inline::Text {
                        text: "Note".into(),
                        props: RunProps::default(),
                    },
                ],
                ..Default::default()
            })],
        });
    }
    let source = compose::write(&doc).unwrap().package;
    let strict = Options::new().on_loss(litchi_convert::OnLoss::Fail);
    let written = litchi_convert::word::docx_to_doc(&source, &strict)
        .unwrap()
        .output;
    // Checking note text should not build a second tree of formatted paragraphs.
    assert_eq!(written.document().story_index_diagnostics().builds, 0);
    let binary = written.to_bytes().unwrap();
    let output = convert(&binary, FileFormat::Docx, &strict).unwrap().output;
    let back = compose::read(&litchi_docx::Package::from_bytes(&output).unwrap())
        .unwrap()
        .0;
    let format = |r: &RunProps| {
        (
            r.size,
            r.bold.unwrap_or(false),
            r.vertical.unwrap_or(VerticalAlign::Baseline),
        )
    };
    for i in 0..96 {
        let Block::Paragraph(host) = &back.body[i] else {
            panic!()
        };
        let Inline::NoteReference { kind, index, props } = host.inlines.last().unwrap() else {
            panic!()
        };
        let notes = if i % 2 == 0 {
            assert_eq!(*kind, NoteKind::Footnote);
            &back.footnotes
        } else {
            assert_eq!(*kind, NoteKind::Endnote);
            &back.endnotes
        };
        assert_eq!(*index, i / 2);
        let Block::Paragraph(note) = &notes[*index].blocks[0] else {
            panic!()
        };
        let Inline::NoteMark { props: number, .. } = &note.inlines[0] else {
            panic!()
        };
        assert_eq!(
            format(props),
            (Some(26), i % 4 < 2, VerticalAlign::Superscript)
        );
        assert_eq!(
            format(number),
            (Some(18), i % 3 == 0, VerticalAlign::Superscript)
        );
        let Block::Paragraph(original) = &doc.body[i] else {
            panic!()
        };
        assert_eq!(format(&host.mark), format(&original.mark), "host {i}");
    }
}

#[test]
fn a_comment_reference_does_not_style_the_host_paragraph_mark() {
    let source =
        std::fs::read("../../test-data/microsoft-office/word/word-review-controls.doc").unwrap();
    let output = convert(&source, FileFormat::Docx, &Options::new())
        .unwrap()
        .output;
    let doc = litchi_docx::compose::read(&litchi_docx::Package::from_bytes(&output).unwrap())
        .unwrap()
        .0;
    use litchi_docx::compose::{Block, Inline};
    let host = doc
        .body
        .iter()
        .find_map(|block| match block {
            Block::Paragraph(p)
                if matches!(p.inlines.last(), Some(Inline::CommentReference { .. })) =>
            {
                Some(p)
            },
            _ => None,
        })
        .unwrap();
    assert_eq!(host.mark.style, None);
    assert_eq!(host.mark.size, None);
}

#[test]
fn a_reference_stays_before_a_break_hyphen_or_symbol() {
    use litchi_convert::OnLoss;
    use litchi_docx::compose::{
        Block, BreakKind, Document, Inline, Note, NoteKind, Paragraph, RunProps, write,
    };
    for tail in [
        Inline::Break {
            kind: BreakKind::Line,
            props: RunProps::default(),
        },
        Inline::NoBreakHyphen(RunProps::default()),
        Inline::SoftHyphen(RunProps::default()),
        Inline::Symbol {
            font: "Symbol".into(),
            character: 0xF061,
            props: RunProps::default(),
        },
    ] {
        let mut doc = Document::default();
        doc.footnotes.push(Note {
            blocks: vec![Block::Paragraph(Paragraph::default())],
        });
        doc.body.push(Block::Paragraph(Paragraph {
            inlines: vec![
                Inline::Text {
                    text: "Start".into(),
                    props: RunProps::default(),
                },
                Inline::NoteReference {
                    kind: NoteKind::Footnote,
                    index: 0,
                    props: RunProps::default(),
                },
                tail,
            ],
            ..Default::default()
        }));
        let input = write(&doc).unwrap().package.to_bytes().unwrap();
        let result = convert(
            &input,
            FileFormat::Doc,
            &Options::new().on_loss(OnLoss::Fail),
        )
        .unwrap();
        let doc = litchi_doc::Package::from_bytes(&result.output)
            .unwrap()
            .document();
        assert_eq!(doc.footnotes().unwrap()[0].reference_position, 5);
    }
}

#[test]
fn a_comment_alone_keeps_the_host_paragraph_end() {
    use litchi_docx::compose::{self, Block, Comment, Document, Inline, Paragraph, RunProps};
    let red = Some(Some(litchi_core::RGBColor::new(170, 0, 0)));
    let text = |s: &str| Inline::Text {
        text: s.into(),
        props: RunProps::default(),
    };
    let source = Document {
        body: vec![Block::Paragraph(Paragraph {
            mark: RunProps {
                color: red,
                size: Some(20),
                italic: Some(true),
                ..Default::default()
            },
            inlines: vec![
                text("Host"),
                Inline::CommentReference {
                    index: 0,
                    props: RunProps::default(),
                },
            ],
            ..Default::default()
        })],
        comments: vec![Comment {
            author: "Author".into(),
            blocks: vec![Block::Paragraph(Paragraph {
                inlines: vec![text("Body")],
                ..Default::default()
            })],
            ..Default::default()
        }],
        ..Default::default()
    };
    let bytes = compose::write(&source).unwrap().package.to_bytes().unwrap();
    let binary = convert(&bytes, FileFormat::Doc, &Options::new()).unwrap();
    let output = convert(&binary.output, FileFormat::Docx, &Options::new()).unwrap();
    let back = compose::read(&litchi_docx::Package::from_bytes(&output.output).unwrap())
        .unwrap()
        .0;
    let Block::Paragraph(host) = &back.body[0] else {
        panic!()
    };
    assert_eq!(host.mark.italic, Some(true));
    assert_eq!(host.mark.size, Some(20));
    assert_eq!(host.mark.color, red);
}

#[test]
fn word_comment_keeps_its_minute_and_range_in_doc() {
    let source =
        include_bytes!("../../../test-data/microsoft-office/word/word-text-structure.docx");
    let bytes = convert(source, FileFormat::Doc, &Options::new())
        .unwrap()
        .output;
    let doc = litchi_doc::Package::from_bytes(&bytes).unwrap().document();
    let comments = doc.comments().unwrap();
    assert_eq!(comments.len(), 1);
    let c = &comments[0];
    assert_eq!(c.author, "Ryker Zhu");
    assert_eq!(c.initials, "RZ");
    assert_eq!(
        c.extended_metadata.unwrap().modified_at,
        litchi_doc::DateTime::from_minute(2026, 10, 15, 13, 22)
    );
    assert_eq!(c.range_end, Some(c.reference_position));
    assert_eq!(
        c.reference_position - c.range_start.unwrap(),
        "Paragraph alpha: left aligned.".len() as u32
    );
}

#[cfg(feature = "odt")]
#[test]
fn picture_runs_keep_their_note_paragraph_and_placement_size() {
    use litchi_doc::image::PictureFields;
    let frame = |width| {
        format!(
            r#"<d:frame t:anchor-type="as-char" v:width="{width}in" v:height="0.5in"><d:image><o:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aRZkAAAAASUVORK5CYII=</o:binary-data></d:image></d:frame>"#
        )
    };
    let note = |kind: &str, width| {
        format!(
            r#"<t:note t:note-class="{kind}"><t:note-citation>1</t:note-citation><t:note-body><t:p>A😀{}B</t:p><t:p>C{}</t:p></t:note-body></t:note>"#,
            frame(width),
            frame(3)
        )
    };
    let source = format!(
        r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
        xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
        o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3">
        <o:body><o:text><t:p>Host{} and {}</t:p></o:text></o:body></o:document>"#,
        note("footnote", 1),
        note("endnote", 2)
    );
    let docx = convert(source.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    for input in [source.as_bytes(), &docx.output] {
        let out = convert(input, FileFormat::Doc, &Options::new()).unwrap();
        let doc = litchi_doc::Package::from_bytes(&out.output)
            .unwrap()
            .document();
        for (story, width) in [(Story::Footnote, 1440), (Story::Endnote, 2880)] {
            let paragraphs = doc.story_paragraphs(story).unwrap();
            for (i, (text, width)) in [("A😀\u{1}B", width), ("C\u{1}", 4320)]
                .into_iter()
                .enumerate()
            {
                assert!(
                    paragraphs[i].text().unwrap().ends_with(text),
                    "{story:?} {i}"
                );
                let runs = paragraphs[i].runs().unwrap();
                let images: Vec<_> = runs.iter().filter_map(litchi_doc::Run::image).collect();
                assert_eq!(images.len(), 1);
                let pic = PictureFields::try_parse(
                    doc.data_stream().unwrap(),
                    images[0].pic_offset() as usize,
                )
                .unwrap();
                assert_eq!((pic.dxa_goal, pic.dya_goal), (width, 720));
                assert!(
                    doc.image_data(images[0])
                        .unwrap()
                        .data()
                        .unwrap()
                        .starts_with(b"\x89PNG")
                );
            }
        }
    }
}

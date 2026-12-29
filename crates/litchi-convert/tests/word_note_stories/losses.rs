use super::*;

fn replace_part(input: &[u8], part: &str, from: &str, to: &str) -> Vec<u8> {
    let mut package = litchi_opc::OpcPackage::from_bytes(input, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new(part).unwrap();
    let xml = std::str::from_utf8(package.get_part(&uri).unwrap().blob()).unwrap();
    assert!(xml.contains(from), "{xml}");
    let replaced = xml.replacen(from, to, 1);
    package
        .replace_part_payloads(vec![(uri, replaced.into_bytes())])
        .unwrap();
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    output
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_note_symbols_follow_literal_or_explicit_separators() {
    let strict = Options::new().on_loss(OnLoss::Fail);
    for kind in [NoteKind::Footnote, NoteKind::Endnote] {
        let mut model = notes(kind, &[&["A😀B"]]);
        let note = model
            .footnotes
            .iter_mut()
            .chain(&mut model.endnotes)
            .next()
            .unwrap();
        let Block::Paragraph(p) = &mut note.blocks[0] else {
            unreachable!()
        };
        p.inlines.push(Inline::Symbol {
            font: "Wingdings".into(),
            character: 0xf061,
            props: Default::default(),
        });
        p.inlines.push(text("\u{f061}Z"));
        let part = match kind {
            NoteKind::Footnote => "/word/footnotes.xml",
            NoteKind::Endnote => "/word/endnotes.xml",
        };
        let input = docx(&model);
        for (literal, explicit) in [
            ("&#9;", "<w:tab/>"),
            ("&#13;", "<w:cr/>"),
            ("&#10;", "<w:br/>"),
            ("&#9;&#13;&#10;&#9;", "<w:tab/><w:cr/><w:br/><w:tab/>"),
        ] {
            let bytes = |middle: &str| {
                let source = replace_part(&input, part, "A😀B", &format!("A😀{middle}B"));
                convert(&source, FileFormat::Rtf, &strict).unwrap().output
            };
            for rtf in [bytes(literal), bytes(&format!("</w:t>{explicit}<w:t>"))] {
                let back = readback(&rtf);
                let n = back.footnotes.iter().chain(&back.endnotes).next().unwrap();
                let fonts: Vec<_> = n
                    .blocks
                    .iter()
                    .flat_map(|b| {
                        let Block::Paragraph(p) = b else {
                            unreachable!()
                        };
                        p.inlines.iter().filter_map(|i| match i {
                            Inline::Text { text, props } if text.contains('\u{f061}') => {
                                props.fonts.high_ansi.as_deref()
                            },
                            _ => None,
                        })
                    })
                    .collect();
                assert_eq!(fonts, ["Wingdings", "Times New Roman"]);
            }
        }
    }
}

fn citation(kind: NoteKind, index: usize) -> Inline {
    Inline::NoteReference {
        kind,
        index,
        props: Default::default(),
    }
}

fn lost_notes(result: &litchi_convert::Report) -> Vec<(litchi_convert::Story, usize)> {
    result
        .findings_in(litchi_convert::Category::FootnotesEndnotes)
        .map(|finding| {
            let litchi_convert::Location::Note { story, index } = finding.location else {
                panic!("{finding:?}")
            };
            (story, index)
        })
        .collect()
}

#[test]
fn flattened_text_boxes_name_each_reference_and_keep_the_body_citation() {
    use litchi_convert::Story;
    for (kind, story, tag) in [
        (NoteKind::Footnote, Story::Footnote, "footnoteReference"),
        (NoteKind::Endnote, Story::Endnote, "endnoteReference"),
    ] {
        for shared in [true, false] {
            let mut model = notes(kind, &[&["Body note"], &["Box note"]]);
            let index = usize::from(!shared);
            if shared {
                model.footnotes.truncate(1);
                model.endnotes.truncate(1);
            }
            model.body = vec![
                paragraph(vec![text("Main"), citation(kind, 0), text("tail")]),
                paragraph(vec![text("BOX")]),
            ];
            let inside = format!(
                r#"<w:txbxContent><w:p><w:r><w:t>A</w:t><w:{tag} w:id="{}"/><w:t>B</w:t></w:r></w:p></w:txbxContent>"#,
                index + 1
            );
            for drawing in [
                format!(
                    r#"<w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">{inside}</wp:anchor></w:drawing>"#
                ),
                format!(
                    r#"<w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape><v:textbox>{inside}</v:textbox></v:shape></w:pict>"#
                ),
            ] {
                let input = replace_part(
                    &docx(&model),
                    "/word/document.xml",
                    "<w:t>BOX</w:t>",
                    &drawing,
                );
                let result = convert(&input, FileFormat::Doc, &Options::new()).unwrap();
                assert_eq!(lost_notes(&result.report), [(story, index)]);
                let repeated =
                    replace_part(&input, "/word/document.xml", &drawing, &drawing.repeat(2));
                let both = convert(&repeated, FileFormat::Doc, &Options::new()).unwrap();
                assert_eq!(lost_notes(&both.report), [(story, index); 2]);
                assert!(
                    convert(
                        &input,
                        FileFormat::Doc,
                        &Options::new().on_loss(OnLoss::Fail)
                    )
                    .is_err()
                );
                let back = readback(&result.output);
                assert_eq!(bodies(&back), [["Body note"]]);
                let Block::Paragraph(p) = &back.body[0] else {
                    unreachable!()
                };
                assert!(
                    matches!(p.inlines.as_slice(), [Inline::Text{text: before,..},Inline::NoteReference {kind:k,index:0,..},Inline::Text{text:after,..}] if before=="Main" && *k==kind && after=="tail")
                );
            }
        }
    }
}

#[test]
fn drawing_extensions_are_not_note_references() {
    use litchi_convert::Story;
    const WP: &str = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    let strict = Options::new().on_loss(OnLoss::Fail);
    for (kind, story, tag) in [
        (NoteKind::Footnote, Story::Footnote, "footnoteReference"),
        (NoteKind::Endnote, Story::Endnote, "endnoteReference"),
    ] {
        let mut model = notes(kind, &[&["Body note"]]);
        model.body = vec![
            paragraph(vec![text("Main"), citation(kind, 0)]),
            paragraph(vec![text("BOX")]),
        ];
        let source = docx(&model);
        let drawing = |inside: &str| {
            format!(
                r#"<w:drawing><wp:anchor xmlns:wp="{WP}"><wp:docPr id="1" name="Box"><a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri="urn:example:other"><o:{tag} xmlns:o="urn:example:other" id="1"/></a:ext></a:extLst></wp:docPr><w:txbxContent><w:p><w:r><w:t>A</w:t>{inside}</w:r></w:p></w:txbxContent></wp:anchor></w:drawing>"#
            )
        };
        let input = |inside: &str| {
            let part = "/word/document.xml";
            replace_part(&source, part, "<w:t>BOX</w:t>", &drawing(inside))
        };
        let plain = convert(&input(""), FileFormat::Doc, &strict).unwrap();
        assert_eq!(lost_notes(&plain.report), []);
        assert_eq!(bodies(&readback(&plain.output)), [["Body note"]]);
        // A box inside a box follows the same rule at both levels.
        let real = format!(r#"<w:{tag} w:id="1"/>"#);
        for (inside, lost) in [(drawing(""), 0), (drawing(&real), 1)] {
            let nested = convert(&input(&inside), FileFormat::Doc, &Options::new()).unwrap();
            assert_eq!(lost_notes(&nested.report), vec![(story, 0); lost]);
        }
    }
}

#[test]
fn header_and_footer_losses_are_distinct_from_unused_definitions() {
    use litchi_convert::Story;
    for (kind, story) in [
        (NoteKind::Footnote, Story::Footnote),
        (NoteKind::Endnote, Story::Endnote),
    ] {
        let mut model = notes(kind, &[&["header"], &["body"], &["orphan"]]);
        model.body = vec![paragraph(vec![text("Main"), citation(kind, 1)])];
        let mut section = compose::Section {
            end: 1,
            props: Default::default(),
            headers: Default::default(),
            footers: Default::default(),
        };
        section.headers.default = Some(vec![table(vec![vec![paragraph(vec![
            text("Header"),
            citation(kind, 0),
            citation(kind, 1),
        ])]])]);
        section.footers.default = Some(vec![paragraph(vec![text("Footer"), citation(kind, 0)])]);
        model.sections.push(section);
        let input = docx(&model);
        for part in ["/word/header1.xml", "/word/footer1.xml"] {
            let broken = replace_part(&input, part, r#"w:id="1""#, r#"w:id="42""#);
            let result = convert(&broken, FileFormat::Doc, &Options::new()).unwrap();
            assert!(
                result
                    .report
                    .findings_in(litchi_convert::Category::FootnotesEndnotes)
                    .any(|f| f.reason == litchi_convert::Reason::UnreadableSource),
                "{part}"
            );
        }
        for target in [
            FileFormat::Doc,
            #[cfg(feature = "rtf")]
            FileFormat::Rtf,
            #[cfg(feature = "odt")]
            FileFormat::Odt,
        ] {
            let result = convert(&input, target, &Options::new()).unwrap();
            let mut findings = lost_notes(&result.report);
            findings.sort_by_key(|(_, index)| *index);
            assert_eq!(
                findings,
                [(story, 0), (story, 0), (story, 1), (story, 2)],
                "{kind:?} {target:?}"
            );
            let back = readback(&result.output);
            assert_eq!(bodies(&back), [["body"]]);
        }
    }
}

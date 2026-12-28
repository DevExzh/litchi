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

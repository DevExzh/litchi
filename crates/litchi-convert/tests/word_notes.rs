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

//! Inline content in document Markdown: hyperlinks, footnotes, endnotes,
//! pictures and fields of binary Word and RTF documents.
#![cfg(all(feature = "markdown", any(feature = "doc", feature = "rtf")))]

use std::path::PathBuf;

fn fixture(path: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data")
        .join(path)
}

#[cfg(feature = "doc")]
mod doc {
    use litchi_markdown::ToMarkdown;
    use litchi_ops::open;

    use super::fixture;

    #[test]
    fn hyperlinks_become_markdown_links() {
        let markdown = open(fixture("ole/doc/hyperlink.doc"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert_eq!(
            markdown,
            "Before text; [<u>Hyperlink text</u>](<http://testuri.org/>); after text\n\n"
        );
    }

    #[test]
    fn macro_buttons_without_a_result_show_their_button_text() {
        // An HTML anchor converted to Word: a `PRIVATE` field holding the
        // address, then `MACROBUTTON HtmlResAnchor` and the anchor text.
        let markdown = open(fixture("govdocs1/doc/532241.doc"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(
            markdown.contains("is described in <u>AO 96\\-OSS\\-03</u>.\n"),
            "{markdown:?}"
        );
        assert!(!markdown.contains("MACROBUTTON"), "{markdown:?}");
        assert!(!markdown.contains("HREF"), "{markdown:?}");
    }

    #[test]
    fn symbol_fields_show_their_character() {
        // `SYMBOL 221 \f "Symbol"` fields around a heading, each with an
        // empty stored result: the Symbol-font character in its
        // private-use form.
        let markdown = open(fixture("govdocs1/doc/065707.doc"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(
            markdown.contains("\n\u{f0dd} The Inner D\\-ring \u{f0dd}\n"),
            "{markdown:?}"
        );
        assert!(!markdown.contains("symbol 221"), "{markdown:?}");
    }

    #[test]
    fn footnotes_and_endnotes_become_note_definitions() {
        let markdown = open(fixture("ole/doc/inline-endnote-and-footnote.doc"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(
            markdown.contains("Table[^fn-1] of contents:[^en-1]\n\n"),
            "{markdown:?}"
        );
        assert!(
            markdown.ends_with("[^fn-1]: This is a footnote\n[^en-1]: This is an endnote\n"),
            "{markdown:?}"
        );
        // The note texts are written once, in their definitions.
        assert_eq!(markdown.matches("This is a footnote").count(), 1);
    }

    #[test]
    fn notes_holding_tables_keep_them_in_their_definitions() {
        let markdown = open(fixture("ole/doc/tdf71749_with_footnote.doc"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(markdown.contains("Target 2[^fn-2]"), "{markdown:?}");
        assert!(
            markdown
                .contains("[^fn-2]: Production  details\n    \n    | numcom | L1 | L2 | Total |"),
            "{markdown:?}"
        );
    }

    #[test]
    fn pictures_become_data_uri_images() {
        let markdown = open(fixture("ole/doc/PngPicture.doc"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(
            markdown.contains("\n\n![](<data:image/png;base64,iVBORw0KGgo"),
            "{markdown:?}"
        );
    }

    #[test]
    fn field_instructions_are_hidden_and_results_shown() {
        let markdown = open(fixture("ole/doc/cfb-truncated-final-sector.doc"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(
            markdown.starts_with("12/5/2023 2:08:00 PM\n\n"),
            "{markdown:?}"
        );
        assert!(!markdown.contains("SAVEDATE"), "{markdown:?}");
    }
}

#[cfg(feature = "rtf")]
mod rtf {
    use litchi_markdown::ToMarkdown;
    use litchi_ops::{Code, open, open_bytes};

    use super::fixture;

    fn markdown(source: &str) -> litchi_ops::Result<String> {
        open_bytes(source.as_bytes().to_vec())?.to_markdown()
    }

    #[test]
    fn word_quote_fields_show_only_the_cached_result() {
        let source = r#"{\rtf1\ansi{\upr{\stylesheet{\s0 ?;}}{\*\ud\uc0{\stylesheet{\s0 {\uc1\u31456 ?};}}}}Before{\field\fldlock{\*\fldinst QUOTE "instruction"}{\fldrslt Value}}After\par}"#;
        assert_eq!(markdown(source).unwrap(), "BeforeValueAfter\n\n");
        assert!(markdown(&source.replace(r"{\fldrslt Value}", "")).is_err());
    }

    #[test]
    fn hyperlinks_become_markdown_links_where_their_fields_stand() {
        let markdown = open(fixture("rtf/hyperlink.rtf"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert_eq!(
            markdown,
            "Hello[world](<http://en.wikipedia.org/wiki/World>)\\!\n\n"
        );
        let markdown = open(fixture("rtf/typed_hyperlinks_and_references.rtf"))
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(
            markdown.starts_with(
                "Before[Link text](<https://example.invalid/document#chapter-1> \"Read preview\")Reference textPage textNote textAfter"
            ),
            "{markdown:?}"
        );
    }

    #[test]
    fn footnotes_and_endnotes_become_note_definitions() {
        let source = r#"{\rtf1\ansi First{\footnote\pard\plain {\super\chftn} Note one.}\par Second{\footnote\ftnalt\pard\plain End note.}, see {\field{\*\fldinst HYPERLINK "https://example.org/a b" \\o "Tip"}{\fldrslt the site}}.\par}"#;
        assert_eq!(
            markdown(source).unwrap(),
            "First[^fn-1]\n\nSecond[^en-1], see [the site](<https://example.org/a%20b> \"Tip\").\n\n[^fn-1]: Note one.\n[^en-1]: End note.\n"
        );
    }

    #[test]
    fn other_field_results_show_as_plain_text() {
        let source = r#"{\rtf1\ansi Page {\field{\*\fldinst PAGE}{\fldrslt 3}} of {\field{\*\fldinst HYPERLINK}{\fldrslt *nine*}}.\par}"#;
        assert_eq!(markdown(source).unwrap(), "Page 3 of \\*nine\\*.\n\n");
    }

    #[test]
    fn nested_field_results_show_inside_their_field() {
        let source = r#"{\rtf1\ansi Go {\field{\*\fldinst HYPERLINK "https://example.org/"}{\fldrslt see {\field{\*\fldinst REF ch2}{\fldrslt Chapter 2}} now}}.\par}"#;
        assert_eq!(
            markdown(source).unwrap(),
            "Go [see Chapter 2 now](<https://example.org/>).\n\n"
        );
    }

    #[test]
    fn hyperlinks_nested_in_another_field_result_become_links() {
        let source = r#"{\rtf1\ansi Go {\field{\*\fldinst REF ch2}{\fldrslt see {\field{\*\fldinst HYPERLINK "https://example.org/"}{\fldrslt site}} now}}.\par}"#;
        assert_eq!(
            markdown(source).unwrap(),
            "Go see [site](<https://example.org/>) now.\n\n"
        );

        let nested = r#"{\rtf1\ansi Go {\field{\*\fldinst HYPERLINK "https://example.org/"}{\fldrslt see {\field{\*\fldinst HYPERLINK "https://example.net/"}{\fldrslt site}}}}.\par}"#;
        let error = markdown(nested).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedElement, "{error:?}");
        assert!(
            error.message().contains("inside another hyperlink"),
            "{error:?}"
        );
    }

    #[test]
    fn field_results_spanning_lines_become_paragraphs() {
        let source = r#"{\rtf1\ansi A {\field{\*\fldinst INCLUDETEXT "part.rtf"}{\fldrslt one\par two}} B\par}"#;
        assert_eq!(markdown(source).unwrap(), "A one\n\ntwo B\n\n");

        let toc = r#"{\rtf1\ansi {\field{\*\fldinst TOC \\o "1-3"}{\fldrslt {\field{\*\fldinst HYPERLINK \\l "_Toc1"}{\fldrslt Intro\tab {\field{\*\fldinst PAGEREF _Toc1}{\fldrslt 1}}}}\par Scope\tab 2\par}}Body\par}"#;
        assert_eq!(
            markdown(toc).unwrap(),
            "[Intro\t1](<#_Toc1>)\n\nScope\t2\n\nBody\n\n"
        );
    }

    #[test]
    fn field_results_in_table_cells_and_notes_are_placed() {
        let cell = r#"{\rtf1\ansi Before\par\trowd\cellx2000\intbl A {\field{\*\fldinst PAGE}{\fldrslt 3}} B\cell\row\pard After\par}"#;
        let output = markdown(cell).unwrap();
        assert!(output.contains("A 3 B"), "{output:?}");

        let link = r#"{\rtf1\ansi Before\par\trowd\cellx2000\intbl A {\field{\*\fldinst HYPERLINK "https://example.org/"}{\fldrslt site}}\cell\row\pard After\par}"#;
        let output = markdown(link).unwrap();
        assert!(
            output.contains("A [site](<https://example.org/>)"),
            "{output:?}"
        );

        let note = r#"{\rtf1\ansi Text{\footnote\pard\plain {\super\chftn} See page {\field{\*\fldinst PAGE}{\fldrslt 7}}.}\par}"#;
        assert_eq!(
            markdown(note).unwrap(),
            "Text[^fn-1]\n\n[^fn-1]: See page 7.\n"
        );

        // A blank form-field placeholder in a cell carries no content.
        let blank = r#"{\rtf1\ansi Before\par\trowd\cellx2000\intbl A {\field{\*\fldinst FORMTEXT}{\fldrslt 膔\'20膔\'20}}\cell\row\pard After\par}"#;
        assert!(markdown(blank).is_ok());
    }

    #[test]
    fn notes_in_table_cells_are_refused() {
        let note = r#"{\rtf1\ansi Before\par\trowd\cellx2000\intbl A{\footnote X}\cell\row\pard After\par}"#;
        let error = markdown(note).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedElement, "{error:?}");
        assert!(error.message().contains("table cell"), "{error:?}");
    }
}

#[cfg(feature = "rtf")]
#[test]
fn markdown_shows_current_rtf_notes_links_and_fields() {
    use litchi_ops::markdown::{MarkdownExport, MarkdownOptions};
    for fragment in [
        r"{\footnote A{\deleted old}B}{\footnote\ftnalt {\deleted old}C}",
        r"{\field{\*\fldinst PAGE}{\fldrslt {\deleted old}A}}",
        r#"{\field{\*\fldinst HYPERLINK "https://example.org/"}{\fldrslt A{\deleted old}B}}"#,
        r"{\field{\*\fldinst QUOTE value}{\fldrslt A{\deleted old{\field{\*\fldinst PAGE}{\fldrslt old}}}B}}",
        r"{\mvf old}A",
    ] {
        let input = format!(r"{{\rtf1\ansi Body{fragment}}}");
        let file = litchi_ops::open_bytes(input.as_bytes()).unwrap();
        let (output, warnings) = file
            .export_markdown_with_warnings(&MarkdownOptions::new(), &MarkdownExport::new())
            .unwrap();
        assert!(
            output.text.contains('A') && !output.text.contains("old"),
            "{fragment}: {}",
            output.text
        );
        assert!(
            !warnings
                .iter()
                .any(|w| w.to_string().contains("deleted text"))
        );
        assert_eq!(file.to_bytes().unwrap(), input.as_bytes());
    }
}

#[cfg(feature = "rtf")]
#[test]
fn word_shape_fields_show_current_text_and_report_missing_dump_objects() {
    use litchi_markdown::ToMarkdown;
    let input=br"{\rtf1 A{\field{\*\fldinst SHAPE}{\fldrslt{\shp{\*\shpinst{\sp{\sn shapeType}{\sv 202}}{\shptxt Left{\deleted Old}Right\par}}}}}}B}";
    let file = litchi_ops::open_bytes(input).unwrap();
    let markdown = file.to_markdown().unwrap();
    assert!(
        markdown.contains("LeftRight") && !markdown.contains("Old"),
        "{markdown}"
    );
    assert!(
        file.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("text boxes"))
    );
}

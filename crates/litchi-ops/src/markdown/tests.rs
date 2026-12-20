//! Markdown tests: the facade's in-source Markdown tests for its `Document`,
//! ported onto `File` with the same fixtures and outputs, and the `File`
//! dispatch: workbooks, locked and signed files, and the family views.
//!
//! Refusals that the facade reported as a string-flattened
//! `Error::Unsupported` are asserted through the typed code here.

#![allow(
    clippy::expect_used,
    clippy::unwrap_used,
    clippy::panic,
    reason = "test assertions panic by design"
)]

#[allow(unused_imports, reason = "used by the suites of the enabled formats")]
use litchi_markdown::{MarkdownOptions, ToMarkdown};

#[cfg(any(
    feature = "doc",
    feature = "docx",
    feature = "ppt",
    feature = "pptx",
    feature = "xls",
    feature = "xlsx",
    feature = "xlsb",
    feature = "rtf",
    feature = "odt",
    feature = "ods",
    feature = "odp"
))]
#[allow(unused_imports, reason = "used by the suites of the enabled formats")]
use crate::tests::test_data;
#[allow(unused_imports, reason = "used by the suites of the enabled formats")]
use crate::{Code, File};

#[cfg(feature = "doc")]
#[test]
fn doc_markdown_omits_comment_stories_and_keeps_annotated_words() {
    use litchi_doc::writer::CommentEntry;
    let mut builder = litchi_doc::Builder::new();
    builder.add_paragraph("Before selected after").unwrap();
    builder.add_comment(CommentEntry::new(3, "Private review", "Author", "A").with_range(7, 15));
    let mut out = std::io::Cursor::new(Vec::new());
    builder.build().unwrap().write_to(&mut out).unwrap();
    let file = crate::open_bytes(out.into_inner()).unwrap();
    assert_eq!(file.to_markdown().unwrap(), "Before selected after\n\n");
}

#[cfg(feature = "docx")]
#[test]
fn docx_table_paragraphs_keep_their_boundaries_in_cells_and_markdown() {
    let simple = crate::open(test_data(
        "libreoffice-core/sw/qa/extras/ooxmlexport/data/testTrackChangesInsertedTableCell.docx",
    ))
    .unwrap();
    let native = crate::open(test_data("microsoft-office/word/word-tables-layout.docx")).unwrap();
    let cell = simple.get("/body/tbl[1]/tr[1]/tc[1]").unwrap();
    let text = cell.view().text().unwrap();
    assert_eq!(text.as_deref(), Some("Text 1\nText 11\nText 111"));
    for style in [
        litchi_markdown::LineBreakStyle::Soft,
        litchi_markdown::LineBreakStyle::Hard,
    ] {
        let options = MarkdownOptions::new().with_line_break_style(style);
        let pipe = simple.to_markdown_with_options(&options).unwrap();
        assert!(
            pipe.contains("| Text 1<br>Text 11<br>Text 111 | Text 2 |"),
            "{pipe}"
        );
        let html = native.to_markdown_with_options(&options).unwrap();
        assert!(html.contains("Merged summary<br>TABLE_END"), "{html}");
        assert!(
            html.contains("Nested table follows<br>N1<br>10<br>N2"),
            "{html}"
        );
    }
}

#[cfg(feature = "docx")]
#[test]
fn docx_markdown_omits_review_comments() {
    let file = crate::open(test_data("ooxml/docx/testComment.docx")).unwrap();
    assert_eq!(
        file.to_markdown().unwrap(),
        "this is a comment paragraph\\!\n\n"
    );
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_emphasis_excludes_boundary_spaces() {
    let file = crate::open_bytes(br"{\rtf1\ansi Start{\b  bold }and{\i  italic }end\par}".to_vec())
        .unwrap();
    assert_eq!(
        file.to_markdown().unwrap(),
        "Start **bold** and *italic* end\n\n"
    );
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_markdown_omits_review_comments() {
    let file = crate::open(test_data(
        "libreoffice-core/sw/qa/extras/rtfexport/data/text-with-comment.rtf",
    ))
    .unwrap();
    assert_eq!(
        file.to_markdown().unwrap(),
        "He heard quiet steps behind him.\n\n"
    );
}

#[cfg(feature = "odt")]
#[test]
fn odt_markdown_omits_annotation_metadata_and_content_in_paragraphs_and_tables() {
    let source = br#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
        xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
        xmlns:tab="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:x="http://www.w3.org/1999/xlink"
        xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
        xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
        office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
        <office:master-styles><style:master-page style:name="Standard"><style:header>
        <t:p>Header<o:annotation><t:p><draw:frame draw:name="Private drawing"><draw:image x:href="Pictures/review.png"/></draw:frame></t:p></o:annotation></t:p>
        </style:header></style:master-page></office:master-styles>
        <office:body><office:text>
        <t:h t:outline-level="2">Heading</t:h>
        <t:p>Before <o:annotation o:name="review"><dc:creator>Author</dc:creator>
        <t:p><t:a x:href="https://example.org/">Private link</t:a></t:p></o:annotation>selected<o:annotation-end o:name="review"/> after</t:p>
        <tab:table><tab:table-row><tab:table-cell><t:p>Cell<o:annotation><t:p>Private text</t:p></o:annotation></t:p></tab:table-cell></tab:table-row></tab:table>
        </office:text></office:body></office:document>"#;
    let file = crate::open_bytes(source.to_vec()).unwrap();
    let md = file.to_markdown().unwrap();
    assert!(
        md.contains("## Heading")
            && md.contains("Before selected after")
            && md.contains("| Cell |"),
        "{md:?}"
    );
    assert!(!md.contains("Author") && !md.contains("Private"), "{md:?}");
    let package = litchi_odt::flat::Document::from_bytes(source)
        .unwrap()
        .to_package()
        .unwrap();
    assert_eq!(package.document().unwrap().images().unwrap().len(), 1);
    let bytes = package.to_bytes().unwrap();
    assert_eq!(
        crate::open_bytes(bytes.clone())
            .unwrap()
            .to_markdown()
            .unwrap(),
        md
    );
    let path = crate::tests::temporary_with(&bytes, ".odt");
    assert_eq!(crate::open(path.path()).unwrap().to_markdown().unwrap(), md);
}

#[cfg(feature = "odt")]
#[test]
fn odt_placement_diagnostics_prioritize_links_then_footnotes_then_images() {
    let image = r#"<d:frame><d:image x:href="Pictures/p.png"/></d:frame>"#;
    let footnote = r#"<t:note t:note-class="footnote"><t:note-citation>1</t:note-citation><t:note-body><t:p>Body</t:p></t:note-body></t:note>"#;
    let link = r#"<t:a x:href="https://example.org/">link</t:a>"#;
    for (body, feature) in [
        (format!("{image}{footnote}{link}"), "hyperlinks"),
        (format!("{image}{footnote}"), "footnotes"),
        (image.to_owned(), "images"),
        (
            format!(r#"<t:note t:note-class="bad"/>{link}"#),
            "hyperlinks",
        ),
    ] {
        let flat = format!(
            r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:x="http://www.w3.org/1999/xlink" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:body><office:text><t:p>{body}</t:p></office:text></office:body></office:document>"#
        );
        let bytes = litchi_odt::flat::Document::from_bytes(flat.as_bytes())
            .unwrap()
            .to_package()
            .unwrap()
            .to_bytes()
            .unwrap();
        let path = crate::tests::temporary_with(&bytes, ".odt");
        for file in [
            crate::open_bytes(bytes).unwrap(),
            crate::open(path.path()).unwrap(),
        ] {
            let error = file.to_markdown().unwrap_err();
            assert!(
                error.message().contains(&format!("ODT {feature}")),
                "{error}"
            );
        }
    }
}

#[cfg(feature = "doc")]
#[test]
fn real_doc_inline_images_become_data_uri_images() {
    let file = crate::open(test_data("ole/doc/testPictures.doc")).unwrap();
    for options in [
        MarkdownOptions::new(),
        MarkdownOptions::new().with_styles(false),
    ] {
        let markdown = file.to_markdown_with_options(&options).unwrap();
        assert!(
            markdown.contains("Sunset: ![](<data:image/jpeg;base64,/9j/"),
            "{markdown:.200}"
        );
        assert!(
            markdown
                .contains("PNG inserted from clipboard:\n\n![](<data:image/png;base64,iVBORw0KGgo"),
            "{markdown:.200}"
        );
    }
}

#[cfg(feature = "doc")]
#[test]
fn doc_atx_headings_keep_manual_breaks_on_one_line() {
    for (path, heading) in [
        (
            "govdocs1/doc/532241.doc",
            r"## **ADDENDUM to AO 96\-OSS\-03**",
        ),
        ("ole/doc/watermark.doc", "#  **1\\.\tTERM**"),
    ] {
        let md = crate::open(test_data(path)).unwrap().to_markdown().unwrap();
        assert!(md.lines().any(|line| line == heading), "{path}: {heading}");
    }
}

#[cfg(feature = "doc")]
mod doc_lists {
    use super::*;
    use crate::view::document::Paragraph;

    /// A DOC whose paragraphs carry the given list format override.
    fn doc_with_overrides(paragraphs: &[(&str, Option<u16>)]) -> Vec<u8> {
        let mut builder = litchi_doc::Builder::new();
        for &(text, ilfo) in paragraphs {
            builder
                .add_formatted_paragraph(
                    text,
                    litchi_doc::ParagraphFormatting {
                        ilvl: ilfo.map(|_| 0),
                        ilfo,
                        ..litchi_doc::ParagraphFormatting::default()
                    },
                )
                .unwrap();
        }
        let mut bytes = std::io::Cursor::new(Vec::new());
        builder.build().unwrap().write_to(&mut bytes).unwrap();
        bytes.into_inner()
    }

    #[test]
    fn page_and_column_marks_split_only_between_visible_doc_contents() {
        let mut builder = litchi_doc::Builder::new();
        for text in ["\x0c\x0eTitle\x0e", "\x0eNext\x0cBody\x0c", "\x0e"] {
            builder
                .add_formatted_paragraph(
                    text,
                    litchi_doc::ParagraphFormatting {
                        outline_level: Some(2),
                        ..Default::default()
                    },
                )
                .unwrap();
        }
        let mut output = std::io::Cursor::new(Vec::new());
        builder.build().unwrap().write_to(&mut output).unwrap();
        let file = crate::open_bytes(output.into_inner()).unwrap();
        let real = crate::open(test_data("govdocs1/doc/161786.doc")).unwrap();
        for style in [
            litchi_markdown::LineBreakStyle::Soft,
            litchi_markdown::LineBreakStyle::Hard,
        ] {
            for styles in [false, true] {
                let options = MarkdownOptions::new()
                    .with_styles(styles)
                    .with_line_break_style(style);
                assert_eq!(
                    file.to_markdown_with_options(&options).unwrap(),
                    "### Title\n\n### Next\n\nBody\n\n\n\n"
                );
                let detached = file.document().unwrap().paragraphs().unwrap();
                assert_eq!(detached[2].to_markdown_with_options(&options).unwrap(), "");
                assert_eq!(
                    detached[0].to_markdown_with_options(&options).unwrap(),
                    "### Title"
                );
                assert_eq!(
                    detached[0].runs().unwrap()[0]
                        .to_markdown_with_options(&options)
                        .unwrap(),
                    "Title"
                );
                let md = real.to_markdown_with_options(&options).unwrap();
                let expected = if styles {
                    "### **ABSTRACT Johns Hopkins**"
                } else {
                    "### ABSTRACT Johns Hopkins"
                };
                assert!(md.lines().any(|line| line == expected), "{expected}");
            }
        }
        assert_eq!(
            list_markdown(
                vec![definition(7, &[(1, NumberFormat::Decimal, "%1.")])],
                &[(7, &[])],
                &[("\x0cFirst\x0e", 1, 0), ("\x0eSecond\x0c", 1, 0)],
            )
            .unwrap(),
            "1. First\n\n2. Second\n\n"
        );
    }

    #[test]
    fn doc_breaks_keep_their_kind_across_text_markdown_and_conversion() {
        let bytes = doc_with_overrides(&[("A\x0bB\x0cC\x0eD", None)]);
        let file = crate::open_bytes(bytes).unwrap();
        assert_eq!(file.text().unwrap(), "A\nB\rC\rD\r");
        let node = file.get("/body/p[1]").unwrap();
        assert_eq!(node.view().text().unwrap().as_deref(), Some("A\nB\nC\nD"));
        for styles in [false, true] {
            let soft = MarkdownOptions::new().with_styles(styles);
            let hard = soft.with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
            assert_eq!(
                file.to_markdown_with_options(&soft).unwrap(),
                "A\nB\n\nC\n\nD\n\n"
            );
            assert_eq!(
                file.to_markdown_with_options(&hard).unwrap(),
                "A\\\nB\n\nC\n\nD\n\n"
            );
            #[cfg(feature = "conversion")]
            {
                let converted = file.convert_to(litchi_core::FileFormat::Docx).unwrap();
                let reopened = crate::open_bytes(converted.output).unwrap();
                assert_eq!(
                    reopened.to_markdown_with_options(&hard).unwrap(),
                    "A\\\nB\n\nC\n\nD\n\n"
                );
            }
        }
    }

    #[test]
    fn doc_displayed_paragraphs_runs_nodes_and_views_use_lf() {
        let bytes = doc_with_overrides(&[
            ("Postsecondary Education\x0cTHE PROGRAM", None),
            ("\x0e", None),
        ]);
        let file = crate::open_bytes(bytes).unwrap();
        let doc = file.document().unwrap();
        let paragraphs = doc.paragraphs().unwrap();
        let expected = "Postsecondary Education\nTHE PROGRAM";
        assert_eq!(paragraphs[0].text().unwrap(), expected);
        assert_eq!(paragraphs[0].runs().unwrap()[0].text().unwrap(), expected);
        for path in ["/body/p[1]", "/body/p[1]/r[1]"] {
            assert_eq!(
                file.get(path).unwrap().view().text().unwrap().as_deref(),
                Some(expected)
            );
        }
        assert_eq!(
            file.get("/body/p[2]")
                .unwrap()
                .view()
                .text()
                .unwrap()
                .as_deref(),
            Some("\n")
        );
        assert_eq!(
            file.view(crate::view::Mode::Text).unwrap(),
            format!("{expected}\n\n\n")
        );
        assert_eq!(
            file.text().unwrap(),
            "Postsecondary Education\rTHE PROGRAM\r\r\r"
        );
        let mut bytes = Vec::new();
        doc.write_text_to(&mut bytes, litchi_core::TextOutputOptions::default())
            .unwrap();
        assert_eq!(bytes, b"Postsecondary Education\rTHE PROGRAM\r\r");
    }

    #[test]
    fn doc_cell_breaks_use_html_in_both_styles() {
        let mut builder = litchi_doc::Builder::new();
        let table = builder.add_table(1, 1).unwrap();
        builder
            .set_table_cell_text(table, 0, 0, "A\x0bB\x0cC\x0eD")
            .unwrap();
        let mut bytes = std::io::Cursor::new(Vec::new());
        builder.build().unwrap().write_to(&mut bytes).unwrap();
        let package = litchi_doc::Package::from_bytes(bytes.get_ref()).unwrap();
        let table = &package.document().tables().unwrap()[0];
        assert_eq!(
            table.rows().unwrap()[0].cells().unwrap()[0].text().unwrap(),
            "A\nB\nC\nD"
        );
        let file = crate::open_bytes(bytes.into_inner()).unwrap();
        let node = file.get("/body/tbl[1]/tr[1]/tc[1]").unwrap();
        assert_eq!(node.view().text().unwrap().as_deref(), Some("A\nB\nC\nD"));
        for style in [
            litchi_markdown::LineBreakStyle::Soft,
            litchi_markdown::LineBreakStyle::Hard,
        ] {
            let options = MarkdownOptions::new().with_line_break_style(style);
            assert!(
                file.to_markdown_with_options(&options)
                    .unwrap()
                    .contains("| A<br>B<br>C<br>D |")
            );
        }
    }

    fn doc_paragraphs(bytes: &[u8]) -> Vec<litchi_doc::Paragraph> {
        litchi_doc::raw::Reader::from_bytes(bytes)
            .unwrap()
            .document()
            .unwrap()
            .paragraphs()
            .unwrap()
    }

    #[test]
    fn a_zero_list_format_override_is_a_plain_paragraph() {
        let bytes = doc_with_overrides(&[("first", Some(0)), ("second", None)]);
        let paragraphs = doc_paragraphs(&bytes);
        assert_eq!(paragraphs[0].properties().list_format_override, Some(0));

        let markdown = crate::open_bytes(bytes).unwrap().to_markdown().unwrap();
        assert!(markdown.contains("first\n\nsecond"), "{markdown:?}");

        let paragraph = Paragraph::Doc(paragraphs[0].clone());
        assert_eq!(paragraph.to_markdown().unwrap(), "first");
    }

    use litchi_doc::writer::numbering::{
        ListFormatOverride, ListLevel, ListStructure, NumberFormat,
    };

    /// A list definition with one level per `(start, format, text)`, where
    /// `%N` in the text stands for the number of level `N`.
    fn definition(id: u32, levels: &[(u32, NumberFormat, &str)]) -> ListStructure {
        let mut list = ListStructure::new(id);
        for &(start, format, text) in levels {
            let mut level = ListLevel::new(start, format);
            level.number_text = text.to_owned();
            list.add_level(level);
        }
        list
    }

    /// Markdown of a DOC with `lists`, plain overrides for `overrides`
    /// (one per list identifier, in order, with optional start values), and
    /// paragraphs given as `(text, ilfo, ilvl)`.
    fn list_markdown(
        lists: Vec<ListStructure>,
        overrides: &[(u32, &[(u8, u32)])],
        paragraphs: &[(&str, u16, u8)],
    ) -> crate::Result<String> {
        let mut builder = litchi_doc::Builder::new();
        for list in lists {
            builder.add_list(list);
        }
        for (index, &(list_id, starts)) in overrides.iter().enumerate() {
            let lfo = ListFormatOverride::new(list_id, index as u32 + 1);
            if starts.is_empty() {
                builder.add_list_override(lfo);
            } else {
                builder.add_list_override_start_values(lfo, starts).unwrap();
            }
        }
        for &(text, ilfo, ilvl) in paragraphs {
            builder
                .add_formatted_paragraph(
                    text,
                    litchi_doc::ParagraphFormatting {
                        ilvl: Some(ilvl),
                        ilfo: Some(ilfo),
                        ..litchi_doc::ParagraphFormatting::default()
                    },
                )
                .unwrap();
        }
        let mut bytes = std::io::Cursor::new(Vec::new());
        builder.build().unwrap().write_to(&mut bytes).unwrap();
        crate::open_bytes(bytes.into_inner())?.to_markdown()
    }

    #[test]
    fn arabic_labels_become_ordered_markers_with_word_numbers() {
        let markdown = list_markdown(
            vec![definition(7, &[(3, NumberFormat::Decimal, "%1)")])],
            &[(7, &[]), (7, &[(0, 1)])],
            &[
                ("first", 1, 0),
                ("second", 1, 0),
                ("plain", 0, 0),
                ("third", 1, 0),
                ("restarted", 2, 0),
                ("next", 2, 0),
            ],
        )
        .unwrap();
        assert!(
            markdown
                .contains("3) first\n\n4) second\n\nplain\n\n5) third\n\n1) restarted\n\n2) next"),
            "{markdown:?}"
        );
    }

    #[test]
    fn other_labels_are_written_as_escaped_text() {
        let markdown = list_markdown(
            vec![definition(
                7,
                &[
                    (1, NumberFormat::UpperRoman, "%1."),
                    (1, NumberFormat::Decimal, "%1.%2"),
                    (1, NumberFormat::LowerLetter, "(%3)"),
                ],
            )],
            &[(7, &[])],
            &[
                ("Scope", 1, 0),
                ("Terms", 1, 1),
                ("Detail", 1, 2),
                ("Usage", 1, 0),
                ("More", 1, 1),
            ],
        )
        .unwrap();
        assert!(
            markdown.contains("I. Scope\n\nI.1 Terms\n\n(a) Detail\n\nII. Usage\n\nII.1 More"),
            "{markdown:?}"
        );
    }

    /// The CommonMark HTML of `markdown`, from the workspace's reader.
    fn commonmark_html(markdown: &str) -> String {
        litchi_markdown::reader::Snapshot::read(markdown)
            .unwrap()
            .to_html()
            .unwrap()
    }

    #[test]
    fn items_below_literal_labels_are_never_indented_code() {
        let markdown = list_markdown(
            vec![definition(
                7,
                &[
                    (1, NumberFormat::UpperRoman, "%1."),
                    (1, NumberFormat::UpperLetter, "%2."),
                    (1, NumberFormat::Decimal, "%3."),
                    (1, NumberFormat::LowerLetter, "%4)"),
                ],
            )],
            &[(7, &[])],
            &[
                ("Top", 1, 0),
                ("Sub", 1, 1),
                ("Item one", 1, 2),
                ("Item two", 1, 2),
                ("Deep", 1, 3),
                ("Item three", 1, 2),
            ],
        )
        .unwrap();
        assert!(
            markdown.contains(
                "I. Top\n\nA. Sub\n\n1. Item one\n\n2. Item two\n\na) Deep\n\n3. Item three"
            ),
            "{markdown:?}"
        );
        let html = commonmark_html(&markdown);
        assert!(!html.contains("<pre>"), "{html}");
        assert!(
            html.contains("<ol>\n<li>\n<p>Item one</p>\n</li>\n<li>\n<p>Item two</p>"),
            "{html}"
        );
        assert!(html.contains("<ol start=\"3\">"), "{html}");
        assert!(html.contains("<p>a) Deep</p>"), "{html}");
    }

    #[test]
    fn arabic_items_nest_under_arabic_items() {
        let markdown = list_markdown(
            vec![definition(
                7,
                &[
                    (1, NumberFormat::Decimal, "%1."),
                    (1, NumberFormat::Decimal, "%2."),
                ],
            )],
            &[(7, &[])],
            &[
                ("One", 1, 0),
                ("Inner", 1, 1),
                ("Two", 1, 0),
                ("plain", 0, 0),
                ("Orphan", 1, 1),
            ],
        )
        .unwrap();
        assert!(
            markdown.contains("1. One\n\n   1. Inner\n\n2. Two\n\nplain\n\n1. Orphan"),
            "{markdown:?}"
        );
        let html = commonmark_html(&markdown);
        assert!(!html.contains("<pre>"), "{html}");
        assert!(
            html.contains("<p>One</p>\n<ol>\n<li>Inner</li>\n</ol>"),
            "{html}"
        );
    }

    #[test]
    fn an_unsupported_number_format_is_refused_with_its_name() {
        let error = list_markdown(
            vec![definition(7, &[(1, NumberFormat::Ganada, "%1.")])],
            &[(7, &[])],
            &[("item", 1, 0)],
        )
        .expect_err("Ganada numbering has no rendering");
        assert_eq!(error.code(), Code::UnsupportedElement, "{error:?}");
        assert!(error.message().contains("Ganada"), "{error:?}");
    }

    #[test]
    fn skipped_and_unlisted_paragraphs_stay_plain() {
        let markdown = list_markdown(
            vec![definition(7, &[(1, NumberFormat::Decimal, "%1.")])],
            &[(7, &[])],
            &[
                ("one", 1, 0),
                ("skipped", 1, 12),
                ("none", 0xF801, 0),
                ("two", 1, 0),
            ],
        )
        .unwrap();
        assert!(
            markdown.contains("1. one\n\nskipped\n\nnone\n\n2. two"),
            "{markdown:?}"
        );
    }

    #[test]
    fn legacy_autonumbering_on_an_unlisted_paragraph_is_not_a_list() {
        let mut builder = litchi_doc::Builder::new();
        builder
            .add_formatted_paragraph(
                "kept",
                litchi_doc::ParagraphFormatting {
                    ilvl: Some(12),
                    ilfo: Some(0),
                    legacy_autonumbering: Some(
                        litchi_doc::parts::pap::LegacyAutoNumbering::default(),
                    ),
                    ..litchi_doc::ParagraphFormatting::default()
                },
            )
            .unwrap();
        let mut bytes = std::io::Cursor::new(Vec::new());
        builder.build().unwrap().write_to(&mut bytes).unwrap();
        let markdown = crate::open_bytes(bytes.into_inner())
            .unwrap()
            .to_markdown()
            .unwrap();
        assert!(markdown.contains("kept"), "{markdown:?}");
    }

    #[test]
    fn a_list_paragraph_without_its_document_is_refused() {
        let paragraphs = doc_paragraphs(&doc_with_overrides(&[("item", Some(1))]));
        assert_eq!(paragraphs[0].properties().list_format_override, Some(1));

        let error = Paragraph::Doc(paragraphs[0].clone())
            .to_markdown()
            .expect_err("a DOC list paragraph needs its list definitions");
        assert_eq!(error.code(), Code::UnsupportedElement, "{error:?}");
        assert!(error.message().contains("resolved numbering"), "{error:?}");
    }
}

#[cfg(feature = "docx")]
mod docx {
    use super::*;
    use crate::format::docx::DocxOwner;
    use crate::tests::{content_type, minimal_ooxml};
    use crate::{OpenOptions, SourceMode};

    fn minimal_docx(document_xml: &[u8]) -> Vec<u8> {
        minimal_ooxml("word/document.xml", content_type::DOCX, document_xml, None)
    }

    /// A DOCX package with a styles part, which the package-aware
    /// conversion reads, as the facade's Markdown tests build it.
    fn styled_docx(document_xml: &str) -> Vec<u8> {
        use std::io::Write as _;

        const CONTENT_TYPES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>"#;
        const ROOT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;
        const DOCUMENT_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#;
        const STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>"#;

        let mut archive = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Stored);
        for (name, contents) in [
            ("[Content_Types].xml", CONTENT_TYPES),
            ("_rels/.rels", ROOT_RELS),
            ("word/document.xml", document_xml),
            ("word/_rels/document.xml.rels", DOCUMENT_RELS),
            ("word/styles.xml", STYLES),
        ] {
            archive.start_file(name, options).unwrap();
            archive.write_all(contents.as_bytes()).unwrap();
        }
        archive.finish().unwrap().into_inner()
    }

    #[test]
    fn code_keeps_link_labels_and_projected_text_verbatim() {
        let file = crate::open_bytes(styled_docx(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#,
            r#"<w:p><w:pPr><w:pStyle w:val="Code"/></w:pPr>"#,
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">  *x* = </w:t></w:r>"#,
            r#"<w:hyperlink w:anchor="target"><w:r><w:rPr><w:i/></w:rPr><w:t>[y]</w:t></w:r></w:hyperlink>"#,
            r#"<w:del w:id="1" w:author="Editor"><w:r><w:delText>gone</w:delText></w:r></w:del>"#,
            r#"<w:r><w:br/><w:sym w:font="Symbol" w:char="03B1"/><w:tab/><w:t>~~~</w:t></w:r>"#,
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>2</w:t></w:r></w:fldSimple>"#,
            "</w:p></w:body></w:document>"
        )))
        .unwrap();
        for styles in [true, false] {
            let options = MarkdownOptions::new().with_styles(styles);
            assert_eq!(
                file.to_markdown_with_options(&options).unwrap(),
                "~~~~\n  *x* = [y]\nα\t~~~2\n~~~~\n\n"
            );
        }
    }

    #[test]
    fn code_cannot_silently_discard_an_equation() {
        let xml = concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>"#,
            r#"<w:p><w:pPr><w:pStyle w:val="Code"/></w:pPr>"#,
            "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></w:p></w:body></w:document>"
        );
        let file = crate::open_bytes(styled_docx(xml)).unwrap();
        let error = file.to_markdown().unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedElement);
        assert!(error.message().contains("equation"), "{error:?}");
    }

    #[test]
    fn leading_whitespace_does_not_turn_emphasis_into_indented_code() {
        let file = crate::open_bytes(styled_docx(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#,
            "<w:p><w:r><w:rPr><w:b/></w:rPr><w:tab/><w:t>Label</w:t></w:r></w:p>",
            r#"<w:p><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">    Note</w:t></w:r></w:p>"#,
            "</w:body></w:document>"
        )))
        .unwrap();
        let markdown = file.to_markdown().unwrap();
        let html = litchi_markdown::reader::Snapshot::read(&markdown)
            .unwrap()
            .to_html()
            .unwrap();
        assert_eq!(
            html,
            "<p>\t<strong>Label</strong></p>\n<p>    <em>Note</em></p>\n"
        );
    }

    #[test]
    fn emphasis_surrounds_only_the_visible_content_across_runs() {
        let file = crate::open_bytes(styled_docx(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>"#,
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">ObjectPathId: </w:t></w:r>"#,
            "<w:r><w:t>The</w:t></w:r>",
            r#"<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> first </w:t></w:r>"#,
            r#"<w:r><w:rPr><w:i/></w:rPr><w:t>part&#xA0;</w:t></w:r>"#,
            r#"<w:r><w:rPr><w:b/><w:i/></w:rPr><w:t xml:space="preserve"> and </w:t></w:r>"#,
            "<w:r><w:rPr><w:strike/></w:rPr><w:tab/></w:r>",
            r#"<w:r><w:rPr><w:strike/></w:rPr><w:t xml:space="preserve"> more </w:t></w:r>"#,
            "</w:p></w:body></w:document>"
        )))
        .unwrap();
        let markdown = file.to_markdown().unwrap();
        assert_eq!(
            markdown,
            "**ObjectPathId:** The *first part*\u{a0} ***and*** \t ~~more~~ \n\n"
        );
        let html = litchi_markdown::reader::Snapshot::read(&markdown)
            .unwrap()
            .to_html()
            .unwrap();
        assert!(html.contains("<strong>ObjectPathId:</strong> The <em>first part</em>"));
    }

    #[test]
    fn emphasis_inside_inline_html_keeps_spaces_outside_the_delimiters() {
        let file = crate::open_bytes(styled_docx(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>"#,
            r#"<w:r><w:rPr><w:b/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve"> name </w:t></w:r>"#,
            r#"<w:r><w:rPr><w:i/><w:strike/></w:rPr><w:t xml:space="preserve"> value </w:t></w:r>"#,
            "</w:p></w:body></w:document>"
        )))
        .unwrap();
        let options = MarkdownOptions::new()
            .with_strikethrough_style(litchi_markdown::StrikethroughStyle::Html);
        assert_eq!(
            file.to_markdown_with_options(&options).unwrap(),
            " <u>**name**</u>  <del>*value*</del> \n\n"
        );
    }

    #[test]
    fn emphasis_closes_before_a_break_and_resumes_only_for_styled_text() {
        let xml = concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#,
            "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t><w:br/></w:r><w:r><w:t>plain</w:t></w:r></w:p>",
            "<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>One</w:t><w:br/><w:t>Two</w:t></w:r></w:p>",
            "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t></w:r><w:r><w:br/></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>More</w:t></w:r></w:p></w:body></w:document>"
        );
        let file = crate::open_bytes(styled_docx(xml)).unwrap();
        for (style, br) in [
            (litchi_markdown::LineBreakStyle::Soft, "\n"),
            (litchi_markdown::LineBreakStyle::Hard, "\\\n"),
        ] {
            let md = file
                .to_markdown_with_options(&MarkdownOptions::new().with_line_break_style(style))
                .unwrap();
            assert_eq!(
                md,
                format!("**Bold**{br}plain\n\n*One*{br}*Two*\n\n**Bold**{br}**More**\n\n")
            );
        }
    }

    #[test]
    fn heading_breaks_do_not_leave_emphasis_open_at_style_changes() {
        let bytes = styled_docx(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#,
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Bold</w:t><w:br/></w:r><w:r><w:t>plain</w:t></w:r></w:p>"#,
            r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>plain</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:br/><w:t>Bold</w:t><w:br/></w:r></w:p></w:body></w:document>"#
        ));
        let file = crate::open_bytes(bytes).unwrap();
        for (style, br) in [
            (litchi_markdown::LineBreakStyle::Soft, " "),
            (litchi_markdown::LineBreakStyle::Hard, "<br>"),
        ] {
            let md = file
                .to_markdown_with_options(&MarkdownOptions::new().with_line_break_style(style))
                .unwrap();
            assert_eq!(
                md,
                format!("# **Bold**{br}plain\n\n# plain{br}**Bold**\n\n")
            );
        }
    }

    #[test]
    fn docx_terminal_and_break_only_runs_emit_no_break_marker() {
        let bytes = styled_docx(concat!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#,
            "<w:p><w:r><w:t>End</w:t><w:br/></w:r></w:p>",
            "<w:p><w:r><w:br/></w:r></w:p>",
            "<w:p><w:r><w:rPr><w:b/></w:rPr><w:br/></w:r><w:r><w:t>Next</w:t></w:r></w:p></w:body></w:document>"
        ));
        let file = crate::open_bytes(bytes).unwrap();
        for style in [
            litchi_markdown::LineBreakStyle::Soft,
            litchi_markdown::LineBreakStyle::Hard,
        ] {
            for styled in [false, true] {
                let options = MarkdownOptions::new()
                    .with_line_break_style(style)
                    .with_styles(styled);
                assert_eq!(
                    file.to_markdown_with_options(&options).unwrap(),
                    "End\n\n\n\nNext\n\n"
                );
            }
        }
    }

    #[test]
    fn docx_heading_manual_break_uses_atx_inline_syntax() {
        let bytes = styled_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Title</w:t><w:br/><w:t>Subtitle</w:t></w:r></w:p></w:body></w:document>"#,
        );
        let file = crate::open_bytes(bytes).unwrap();
        assert_eq!(file.to_markdown().unwrap(), "# Title Subtitle\n\n");
        let hard =
            MarkdownOptions::new().with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
        assert_eq!(
            file.to_markdown_with_options(&hard).unwrap(),
            "# Title<br>Subtitle\n\n"
        );
    }

    #[test]
    fn docx_manual_breaks_preserve_literal_backslashes_and_block_boundaries() {
        let bytes = styled_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>A\</w:t><w:br/><w:t>1. B</w:t><w:cr/><w:t>C</w:t><w:br w:type="page"/><w:t>D</w:t></w:r></w:p></w:body></w:document>"#,
        );
        for (_, file) in routes(bytes).0 {
            for styles in [false, true] {
                let options = MarkdownOptions::new().with_styles(styles);
                assert_eq!(
                    file.to_markdown_with_options(&options).unwrap(),
                    "A\\\\\n1\\. B\nC\n\nD\n\n"
                );
                let hard = options.with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
                assert_eq!(
                    file.to_markdown_with_options(&hard).unwrap(),
                    "A\\\\\\\n1\\. B\\\nC\n\nD\n\n"
                );
            }
        }
    }

    const ALT_CHUNK: &[u8] = br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:altChunk r:id="rIdChunk"/><w:p><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>"#;
    const UNKNOWN_BLOCK: &[u8] = br#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:customBodyBlock/><w:p><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>"#;

    /// The three DOCX routes the facade tested: the eager oracle, the owned
    /// source-backed byte route and, where positional sources exist, the
    /// path route. The temporary file of the path route lives as long as
    /// the returned guard.
    fn routes(bytes: Vec<u8>) -> (Vec<(&'static str, File)>, Option<impl Sized>) {
        let mut files = vec![
            (
                "eager",
                crate::open_bytes_with(
                    bytes.clone(),
                    &OpenOptions::new().source_mode(SourceMode::Eager),
                )
                .unwrap(),
            ),
            ("owned", crate::open_bytes(bytes.clone()).unwrap()),
        ];
        #[cfg(any(unix, windows))]
        let guard = {
            let temporary = crate::tests::temporary_with(&bytes, ".docx");
            files.push(("source", crate::open(temporary.path()).unwrap()));
            Some(temporary)
        };
        #[cfg(not(any(unix, windows)))]
        let guard: Option<()> = None;
        (files, guard)
    }

    #[test]
    fn active_alt_chunk_blocks_are_refused_on_every_route() {
        let (files, _guard) = routes(minimal_docx(ALT_CHUNK));
        for (route, file) in files {
            let error = file
                .to_markdown()
                .expect_err("Markdown must not silently drop altChunk blocks");
            assert_eq!(error.code(), Code::UnsupportedElement, "{route}: {error:?}");
            assert!(error.message().contains("altChunk"), "{route}: {error:?}");
            assert_eq!(error.format(), Some(litchi_core::FileFormat::Docx));
        }
    }

    #[test]
    fn active_unknown_blocks_are_refused_on_every_route() {
        let (files, _guard) = routes(minimal_docx(UNKNOWN_BLOCK));
        for (route, file) in files {
            let error = file
                .to_markdown()
                .expect_err("Markdown must not silently drop unknown body blocks");
            assert_eq!(error.code(), Code::UnsupportedElement, "{route}: {error:?}");
            assert!(
                error.message().contains("unmodeled DOCX body blocks"),
                "{route}: {error:?}"
            );
        }
    }

    const BODY_BOOKMARKS: &str = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:bookmarkStart w:id="0" w:name="first"/><w:p><w:r><w:t>before</w:t></w:r></w:p><w:bookmarkEnd w:id="0"/><w:p><w:r><w:t>after</w:t></w:r></w:p></w:body></w:document>"#;

    /// A body-level `bookmarkStart`/`bookmarkEnd` marks a position between
    /// blocks: the elements view and Markdown read past it.
    #[test]
    fn body_level_bookmarks_do_not_block_the_element_view_or_markdown() {
        let (files, _guard) = routes(styled_docx(BODY_BOOKMARKS));
        for (route, file) in files {
            let document = file
                .document()
                .unwrap_or_else(|error| panic!("{route}: {error:?} {}", error.message()));
            let elements = document.elements().unwrap();
            assert_eq!(elements.len(), 2, "{route}");
            assert_eq!(
                file.to_markdown().unwrap(),
                "before\n\nafter\n\n",
                "{route}"
            );
        }
    }

    #[test]
    fn every_route_renders_the_same_markdown() {
        let document = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:t xml:space="preserve"> plain</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#;
        let (files, _guard) = routes(styled_docx(document));
        for (route, file) in files {
            assert_eq!(
                file.to_markdown().unwrap(),
                "# Title\n\n**bold** plain\n\n| A | B |\n|----------|----------|\n\n\n",
                "{route}"
            );
            assert_eq!(
                file.document().unwrap().to_markdown().unwrap(),
                file.to_markdown().unwrap(),
                "{route}: the view and the file render alike"
            );
        }
    }

    #[cfg(any(unix, windows))]
    #[test]
    fn a_source_changed_after_the_cached_package_is_reported() {
        let temporary =
            crate::tests::temporary_copy(&test_data("ooxml/docx/FancyFoot.docx"), ".docx");
        let file = crate::open(temporary.path()).unwrap();
        let File::Docx(docx) = &file else {
            panic!("expected DOCX, got {file:?}");
        };
        let DocxOwner::Source(package) = docx.owner() else {
            panic!("a filesystem DOCX keeps the source owner");
        };
        let expected = package.source_version().unwrap();

        // Fill the handle's Markdown cache, then change the file under it.
        docx.markdown_package()
            .expect("source Markdown package should populate the cache");
        crate::tests::mutate(temporary.path());

        let error = file
            .to_markdown()
            .expect_err("Markdown must reject a stale cached package");
        crate::tests::assert_source_changed(&error, expected);
        // A clone shares the cache, and the same refusal.
        let error = file
            .clone()
            .to_markdown()
            .expect_err("a clone shares the stale cache");
        crate::tests::assert_source_changed(&error, expected);
    }

    #[test]
    fn the_markdown_package_is_built_once_per_handle() {
        let file = crate::open_bytes(styled_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>cached</w:t></w:r></w:p></w:body></w:document>"#,
        ))
        .unwrap();
        let File::Docx(docx) = &file else {
            panic!("expected DOCX, got {file:?}");
        };
        assert!(docx.is_source_backed());
        let first: *const litchi_docx::Package = docx.markdown_package().unwrap();
        let clone = file.clone();
        let File::Docx(cloned) = &clone else {
            unreachable!("a clone keeps its variant");
        };
        let second: *const litchi_docx::Package = cloned.markdown_package().unwrap();
        assert_eq!(first, second, "clones share one materialized package");
        assert_eq!(file.to_markdown().unwrap(), "cached\n\n");
    }

    #[cfg(feature = "yaml")]
    #[test]
    fn front_matter_renders_the_core_properties() {
        let file = crate::open(test_data("ooxml/docx/documentProperties.docx")).unwrap();
        let markdown = file
            .to_markdown_with_options(&MarkdownOptions::new().with_metadata(true))
            .unwrap();
        assert!(markdown.starts_with("---\n"), "{markdown}");
        assert!(markdown.ends_with("Hello World\\!\n\n"), "{markdown}");
    }

    /// Word writes inline math as an `m:oMath` beside the paragraph's runs;
    /// it renders in place, between the runs around it.
    #[cfg(feature = "equation")]
    #[test]
    fn inline_math_beside_runs_renders_in_place() {
        let bytes = styled_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><w:r><w:t xml:space="preserve">Area: </w:t></w:r><m:oMath><m:sSup><m:e><m:r><m:t>r</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath><w:r><w:t xml:space="preserve"> units</w:t></w:r></w:p></w:body></w:document>"#,
        );
        let (files, _guard) = routes(bytes);
        for (route, file) in files {
            for options in [
                MarkdownOptions::new(),
                MarkdownOptions::new().with_styles(false),
            ] {
                assert_eq!(
                    file.to_markdown_with_options(&options).unwrap(),
                    "Area: \\(r^{2}\\) units\n\n",
                    "{route}"
                );
            }
        }
    }

    /// Word writes a display equation as a paragraph holding one
    /// `m:oMathPara`, and may put inline math inside a hyperlink.
    #[cfg(feature = "equation")]
    #[test]
    fn display_math_and_math_inside_a_hyperlink_render() {
        let bytes = styled_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><m:oMathPara><m:oMath><m:r><m:t>x=1</m:t></m:r></m:oMath></m:oMathPara></w:p><w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink w:anchor="eq"><w:r><w:t xml:space="preserve">value </w:t></w:r><m:oMath><m:r><m:t>y</m:t></m:r></m:oMath></w:hyperlink></w:p></w:body></w:document>"#,
        );
        let (files, _guard) = routes(bytes);
        for (route, file) in files {
            assert_eq!(
                file.to_markdown().unwrap(),
                "\n\\[x= 1\\]\n\n\nSee [value \\(y\\)](<#eq>)\n\n",
                "{route}"
            );
        }
    }

    /// A display equation in a table cell renders as inline math in the
    /// cell; an equation the converter cannot read is refused as
    /// unrepresentable, not as a corrupt file.
    #[cfg(feature = "equation")]
    #[test]
    fn cell_equations_render_and_unreadable_equations_are_refused() {
        let bytes = styled_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Law</w:t></w:r></w:p></w:tc><w:tc><w:p><m:oMathPara><m:oMath><m:r><m:t>|x|</m:t></m:r></m:oMath></m:oMathPara></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#,
        );
        let (files, _guard) = routes(bytes);
        for (route, file) in files {
            let markdown = file.to_markdown().unwrap();
            assert!(markdown.contains(r"| Law | \("), "{route}: {markdown}");
            assert!(markdown.contains(r"\vert"), "{route}: {markdown}");
        }
        // Inline math, alone or beside text and display math, keeps its
        // place in the cell.
        let bytes = styled_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:tbl><w:tr><w:tc><w:p><m:oMath><m:r><m:t>a|b</m:t></m:r></m:oMath></w:p></w:tc><w:tc><w:p><w:r><w:t xml:space="preserve">x </w:t></w:r><m:oMath><m:r><m:t>c</m:t></m:r></m:oMath><w:r><w:t xml:space="preserve"> y</w:t></w:r></w:p><w:p><m:oMathPara><m:oMath><m:r><m:t>d</m:t></m:r></m:oMath></m:oMathPara></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#,
        );
        let (files, _guard) = routes(bytes);
        for (route, file) in files {
            let markdown = file.to_markdown().unwrap();
            assert!(
                markdown.contains(r"\(c\) y<br>\(d\) |"),
                "{route}: {markdown}"
            );
            assert!(markdown.contains(r"| \(a"), "{route}: {markdown}");
            assert!(markdown.contains(r"\vert"), "{route}: {markdown}");
        }
        let bytes = styled_docx(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body><w:p><w:r><w:t xml:space="preserve">Sym </w:t></w:r><m:oMath><m:r><w:sym w:font="Symbol" w:char="F061"/></m:r></m:oMath></w:p></w:body></w:document>"#,
        );
        let (files, _guard) = routes(bytes);
        for (route, file) in files {
            let error = file.to_markdown().expect_err("no LaTeX for the equation");
            assert_eq!(error.code(), Code::UnsupportedElement, "{route}: {error:?}");
        }
    }

    #[cfg(not(feature = "yaml"))]
    #[test]
    fn front_matter_needs_the_yaml_feature() {
        let file = crate::open(test_data("ooxml/docx/documentProperties.docx")).unwrap();
        let error = file
            .to_markdown_with_options(&MarkdownOptions::new().with_metadata(true))
            .expect_err("front matter needs the `yaml` feature");
        assert_eq!(error.code(), Code::UnsupportedCapability, "{error:?}");
        assert_eq!(error.suggestion(), Some("enable the `yaml` cargo feature"));
    }
}

#[cfg(feature = "rtf")]
#[test]
fn a_manual_note_break_before_a_link_is_internal_to_the_note() {
    let file = crate::open_bytes(br#"{\rtf1 Body{\footnote One\line {\field{\*\fldinst HYPERLINK "http://x.y/"}{\fldrslt Two}}\line}\par}"#.to_vec()).unwrap();
    let hard = MarkdownOptions::new().with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
    let md = file.to_markdown_with_options(&hard).unwrap();
    assert!(md.contains("One\\\n    [Two](<http://x.y/>)\n"), "{md:?}");
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_literal_cr_lf_and_crlf_use_one_manual_break_each() {
    let file = crate::open(test_data("rtf/hex-crlf-text.rtf")).unwrap();
    let split = crate::open_bytes(br"{\rtf1 {\b A\'0d}{\i \'0aB}\par}".to_vec()).unwrap();
    let note = crate::open_bytes(br"{\rtf1 A\'0d{\footnote X}\'0aB\par}".to_vec()).unwrap();
    for (style, br) in [
        (litchi_markdown::LineBreakStyle::Soft, "\n"),
        (litchi_markdown::LineBreakStyle::Hard, "\\\n"),
    ] {
        for styles in [false, true] {
            let options = MarkdownOptions::new()
                .with_styles(styles)
                .with_line_break_style(style);
            assert_eq!(
                file.to_markdown_with_options(&options).unwrap(),
                format!("foo{br}bar{br}baz{br}quux\n\n")
            );
            assert_eq!(
                note.to_markdown_with_options(&options).unwrap(),
                format!("A{br}[^fn-1]{br}B\n\n[^fn-1]: X\n")
            );
            let (left, right) = if styles { ("**A**", "*B*") } else { ("A", "B") };
            assert_eq!(
                split.to_markdown_with_options(&options).unwrap(),
                format!("{left}{br}{right}\n\n")
            );
        }
    }
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_drops_a_manual_break_immediately_before_a_paragraph_mark() {
    let file = crate::open_bytes(br"{\rtf1 End\line\par Next\par}".to_vec()).unwrap();
    for style in [
        litchi_markdown::LineBreakStyle::Soft,
        litchi_markdown::LineBreakStyle::Hard,
    ] {
        let md = file
            .to_markdown_with_options(&MarkdownOptions::new().with_line_break_style(style))
            .unwrap();
        assert_eq!(md, "End\n\nNext\n\n");
    }
}

#[cfg(all(feature = "ppt", feature = "pptx"))]
#[test]
fn slide_block_edges_keep_the_title_and_drop_terminal_manual_breaks() {
    let hard = MarkdownOptions::new().with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
    let ppt = crate::open(test_data("govdocs1/ppt/164517.ppt"))
        .unwrap()
        .to_markdown_with_options(&hard)
        .unwrap();
    assert!(ppt.starts_with("# Slide 1 What Does an End User Want?\n\n"));
    assert!(!ppt.contains("\\\n\n"));
    let pptx = crate::open(test_data("ooxml/pptx/smartart-simple.pptx"))
        .unwrap()
        .to_markdown_with_options(&hard)
        .unwrap();
    assert!(pptx.starts_with("# Slide 1 This file contains a SmartArt diagram\n\nTesting:"));
}

#[cfg(feature = "pptx")]
#[test]
fn native_powerpoint_table_grid_follows_the_title_on_all_open_routes() {
    let path = test_data("microsoft-office/powerpoint/powerpoint-text-table.pptx");
    let bytes = std::fs::read(&path).unwrap();
    let expected = concat!(
        "# Slide 3 Native table: quantities and totals\n\n",
        "| Item | Quantity | Total |\n",
        "|----------|----------|----------|\n",
        "| Apples | 3 | 3.75 |\n",
        "| Pears | 5 | 12.50 |\n",
        "| Tea | 2 | 9.50 |\n\n",
    );
    for file in [
        crate::open(path).unwrap(),
        crate::open_bytes(bytes.clone()).unwrap(),
        crate::open_bytes_with(
            bytes,
            &crate::OpenOptions::new().source_mode(crate::SourceMode::Eager),
        )
        .unwrap(),
    ] {
        let markdown = file.to_markdown().unwrap();
        assert!(markdown.contains(expected), "{markdown}");
        assert_eq!(markdown.matches("Apples").count(), 1);
        assert_eq!(
            file.presentation().unwrap().to_markdown().unwrap(),
            markdown
        );
        let html = file
            .to_markdown_with_options(
                &MarkdownOptions::new().with_table_style(litchi_markdown::TableStyle::MinimalHtml),
            )
            .unwrap();
        assert!(
            html.contains("<tr><td>Apples</td><td>3</td><td>3.75</td></tr>"),
            "{html}"
        );
    }
}

#[cfg(feature = "pptx")]
#[test]
fn powerpoint_table_at_slide_start_keeps_header_and_merged_cells() {
    let file = crate::open(test_data("ooxml/pptx/shapes.pptx")).unwrap();
    let markdown = file.to_markdown().unwrap();
    assert!(
        markdown.contains(
            "# Slide 4\n\n<table><tr><th>header1</th><th>header2</th><th>header3</th></tr>"
        ),
        "{markdown}"
    );
    assert!(markdown.contains(r#"<tr><td>A3</td><td colspan="2">B3 and C3 are merged</td></tr>"#));
    assert!(markdown.contains(r#"<tr><td>A5</td><td colspan="2"></td></tr>"#));
}

#[cfg(feature = "pptx")]
#[test]
fn blank_powerpoint_table_before_text_keeps_its_grid_and_one_slide_heading() {
    use litchi_opc::{OpcPackage, PackURI};

    let source = std::fs::read(test_data(
        "microsoft-office/powerpoint/powerpoint-text-table.pptx",
    ))
    .unwrap();
    let mut opc = OpcPackage::from_bytes(&source, Default::default()).unwrap();
    let uri = PackURI::new("/ppt/slides/slide3.xml").unwrap();
    let xml = std::str::from_utf8(opc.get_part(&uri).unwrap().blob()).unwrap();
    // Move the intact text shape after the table and clear all twelve cells.
    let first = xml.find("<p:sp>").unwrap();
    let frame = xml.find("<p:graphicFrame>").unwrap();
    let end = xml.find("</p:graphicFrame>").unwrap() + "</p:graphicFrame>".len();
    let mut empty = xml[frame..end].to_owned();
    for value in [
        "Item", "Quantity", "Total", "Apples", "3", "3.75", "Pears", "5", "12.50", "Tea", "2",
        "9.50",
    ] {
        empty = empty.replace(&format!("<a:t>{value}</a:t>"), "<a:t/>");
    }
    let edited = [&xml[..first], &empty, &xml[first..frame], &xml[end..]].concat();
    opc.replace_part_payloads(vec![(uri, edited.into_bytes())])
        .unwrap();
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    let file = crate::open_bytes(bytes).unwrap();
    let markdown = file
        .to_markdown_with_options(
            &MarkdownOptions::new().with_table_style(litchi_markdown::TableStyle::MinimalHtml),
        )
        .unwrap();
    assert_eq!(markdown.matches("# Slide 3").count(), 1);
    let row = "<tr><td></td><td></td><td></td></tr>";
    let expected = format!(
        "# Slide 3\n\n<table><tr><th></th><th></th><th></th></tr>{row}{row}{row}</table>\n\nNative table: quantities and totals"
    );
    assert!(markdown.contains(&expected), "{markdown}");
}

#[cfg(feature = "pptx")]
#[test]
fn native_powerpoint_language_and_font_runs_remain_inline() {
    for (name, expected) in [
        (
            "powerpoint-text-table",
            "Unicode: café 中文 日本語 العربية 😀",
        ),
        (
            "powerpoint-fonts-math-handout",
            "ABCDEFGHIJKLMNOPQRSTUVWXYZ abcdefghijklmnopqrstuvwxyz 0123456789",
        ),
    ] {
        let path = test_data(&format!("microsoft-office/powerpoint/{name}.pptx"));
        let file = crate::open(&path).unwrap();
        let memory = crate::open_bytes(std::fs::read(path).unwrap()).unwrap();
        for style in [
            litchi_markdown::LineBreakStyle::Soft,
            litchi_markdown::LineBreakStyle::Hard,
        ] {
            let options = MarkdownOptions::new().with_line_break_style(style);
            let markdown = file.to_markdown_with_options(&options).unwrap();
            assert!(markdown.lines().any(|line| line == expected), "{markdown}");
            assert_eq!(memory.to_markdown_with_options(&options).unwrap(), markdown);
        }
    }
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_hyperlink_manual_break_is_inside_the_label_in_both_styles() {
    let file = crate::open_bytes(
        br#"{\rtf1{\field{\*\fldinst HYPERLINK "http://x.y/"}{\fldrslt A\line B}}}"#.to_vec(),
    )
    .unwrap();
    for styles in [false, true] {
        let options = MarkdownOptions::new().with_styles(styles);
        assert_eq!(
            file.to_markdown_with_options(&options).unwrap(),
            "[A\nB](<http://x.y/>)\n\n"
        );
        let hard = options.with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
        assert_eq!(
            file.to_markdown_with_options(&hard).unwrap(),
            "[A\\\nB](<http://x.y/>)\n\n"
        );
    }
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_manual_breaks_in_field_results_and_notes_keep_their_positions() {
    let file = crate::open_bytes(br"{\rtf1 A{\field{\*\fldinst REF example}{\fldrslt B\line C\par D}}E{\footnote X{\b \line Y}\par Z}\par F}".to_vec()).unwrap();
    let hard = MarkdownOptions::new().with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
    let markdown = file.to_markdown_with_options(&hard).unwrap();
    assert!(markdown.contains("AB\\\nC\n\nDE"), "{markdown:?}");
    assert!(markdown.contains("X\\\n    Y\n    Z"), "{markdown:?}");
}

#[cfg(feature = "ppt")]
#[test]
fn binary_slide_carriage_returns_stay_in_titles_and_split_body_paragraphs() {
    let file = crate::open(test_data("govdocs1/ppt/123307.ppt")).unwrap();
    for style in [
        litchi_markdown::LineBreakStyle::Soft,
        litchi_markdown::LineBreakStyle::Hard,
    ] {
        let md = file
            .to_markdown_with_options(&MarkdownOptions::new().with_line_break_style(style))
            .unwrap();
        let heading = md.lines().next().unwrap();
        assert!(heading.starts_with("# Slide 1 Keshia Guinn"));
        assert!(heading.contains("David McKay") && heading.contains("Bryan Parson"));
        assert!(md.contains("Tom Baugh, Manager\n\nMary L. Kincaid"));
        assert!(!md.contains('\r'));
    }
}

#[cfg(feature = "ppt")]
#[test]
fn binary_slide_breaks_use_the_heading_or_body_spelling() {
    for (path, soft, hard) in [
        (
            "govdocs1/ppt/213579.ppt",
            "ramps to solve",
            "ramps<br>to solve",
        ),
        (
            "poi/test-data/slideshow/41246-1.ppt",
            "stupidity. \n\\-\\- Prof.",
            "stupidity. \\\n\\-\\- Prof.",
        ),
        (
            "poi/test-data/slideshow/bug61881.ppt",
            "Liver Injury  FDA",
            "Liver Injury<br><br>FDA",
        ),
    ] {
        let file = crate::open(test_data(path)).unwrap();
        for (style, expected) in [
            (litchi_markdown::LineBreakStyle::Soft, soft),
            (litchi_markdown::LineBreakStyle::Hard, hard),
        ] {
            let markdown = file
                .to_markdown_with_options(&MarkdownOptions::new().with_line_break_style(style))
                .unwrap();
            assert!(markdown.contains(expected), "{path}: {expected:?}");
            assert!(!markdown.contains('\x0b'), "{path}");
        }
    }
}

#[cfg(feature = "odp")]
#[test]
fn odp_manual_breaks_preserve_the_order_of_linked_shapes() {
    let file = crate::open(test_data("unified-ops/acceptance-fixtures/parts.odp")).unwrap();
    let soft = file.to_markdown().unwrap();
    let File::Odp(odp) = &file else {
        panic!("expected an ODP presentation")
    };
    let soft_slides = odp.markdown_slide_texts().unwrap();
    let options =
        MarkdownOptions::new().with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
    let hard = file.to_markdown_with_options(&options).unwrap();
    assert!(std::ptr::eq(
        soft_slides,
        odp.markdown_slide_texts().unwrap()
    ));
    assert!(soft.contains("Line one\nLine two\nLine three\nLinked box\nGo\nNext"));
    assert!(hard.contains("Line one\\\nLine two\\\nLine three\nLinked box\nGo\nNext"));
    assert_eq!(hard.replace("\\\n", "\n"), soft);
}

#[cfg(feature = "odp")]
#[test]
fn odp_hard_breaks_distinguish_lines_from_separate_paragraphs() {
    let xml = concat!(
        r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" "#,
        r#"xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" "#,
        r#"xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" "#,
        r#"office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.presentation">"#,
        r#"<office:body><office:presentation><draw:page draw:name="Slide"><draw:frame><draw:text-box>"#,
        "<text:p>Title</text:p><text:p>A<text:line-break/>B</text:p><text:p>C</text:p>",
        "</draw:text-box></draw:frame></draw:page></office:presentation></office:body></office:document>",
    );
    let file = crate::open_bytes(xml.as_bytes().to_vec()).unwrap();
    let hard = MarkdownOptions::new().with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
    assert_eq!(
        file.to_markdown_with_options(&hard).unwrap(),
        "# Slide 1 Title\n\nA\\\nB\nC\n\n"
    );
}

#[cfg(feature = "odt")]
#[test]
fn odt_line_breaks_in_spans_and_direct_text() {
    let bytes = br#"<?xml version="1.0"?><office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:body><office:text><text:p>A<text:line-break/><text:span>B<text:line-break/>C</text:span></text:p><text:p>D</text:p></office:text></office:body></office:document>"#;
    let file = crate::open_bytes(bytes.to_vec()).unwrap();
    for styles in [false, true] {
        let options = MarkdownOptions::new().with_styles(styles);
        assert_eq!(
            file.to_markdown_with_options(&options).unwrap(),
            "A\nB\nC\n\nD\n\n"
        );
        let hard = options.with_line_break_style(litchi_markdown::LineBreakStyle::Hard);
        assert_eq!(
            file.to_markdown_with_options(&hard).unwrap(),
            "A\\\nB\\\nC\n\nD\n\n"
        );
    }
}

#[cfg(all(feature = "odt", any(unix, windows)))]
#[test]
fn a_source_changed_odt_is_reported_after_markdown() {
    use crate::format::odt::OdtOwner;

    let mut builder = litchi_odt::Builder::new();
    builder.add_paragraph("Source-backed ODT").unwrap();
    let temporary =
        crate::tests::temporary_with(&builder.build().unwrap().to_bytes().unwrap(), ".odt");
    let file = crate::open(temporary.path()).unwrap();
    let File::Odt(odt) = &file else {
        panic!("expected ODT, got {file:?}");
    };
    let OdtOwner::Source(document) = odt.owner() else {
        panic!("a filesystem ODT keeps the source owner");
    };
    let expected = document.source_version().unwrap();

    assert_eq!(file.to_markdown().unwrap(), "Source\\-backed ODT\n\n");
    crate::tests::mutate(temporary.path());
    let error = file
        .to_markdown()
        .expect_err("Markdown must reject a stale ODT source");
    crate::tests::assert_source_changed(&error, expected);
}

#[cfg(feature = "pptx")]
#[test]
fn presentations_render_one_section_per_slide() {
    let file = crate::open(test_data(
        "libreoffice-core/oox/qa/unit/data/shape-text-alignment.pptx",
    ))
    .unwrap();
    let markdown = file.to_markdown().unwrap();
    assert!(markdown.starts_with("# Slide 1"), "{markdown}");
    assert_eq!(
        file.presentation().unwrap().to_markdown().unwrap(),
        markdown,
        "the view and the file render alike"
    );
    #[cfg(not(feature = "yaml"))]
    {
        let error = file
            .to_markdown_with_options(&MarkdownOptions::new().with_metadata(true))
            .expect_err("front matter needs the `yaml` feature");
        assert_eq!(error.code(), Code::UnsupportedCapability, "{error:?}");
        assert_eq!(error.format(), Some(litchi_core::FileFormat::Pptx));
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn a_workbook_with_an_empty_stylesheet_uses_general() -> crate::Result<()> {
    let path = test_data("poi/test-data/spreadsheet/47889.xlsx");
    for file in [
        crate::open(&path)?,
        crate::open_bytes(std::fs::read(&path)?)?,
    ] {
        let cell = file.get("/sheet[1]/C5")?;
        assert_eq!(cell.get(crate::vocab::keys::DISPLAY)?.as_deref(), Some("0"));
        assert_eq!(file.query("cell[type=Number]")?.count(), 10);
        assert!(file.to_markdown()?.contains(" | 0 |"));
    }
    Ok(())
}

#[cfg(feature = "xlsx")]
#[test]
fn excel_literal_line_endings_and_encoded_carriage_returns_remain_distinct() {
    use litchi_opc::{OpcPackage, PackURI};
    let source = std::fs::read(test_data(
        "microsoft-office/excel/excel-values-formulas-chart.xlsx",
    ))
    .unwrap();
    let mut opc = OpcPackage::from_bytes(&source, Default::default()).unwrap();
    let shared = PackURI::new("/xl/sharedStrings.xml").unwrap();
    let tab = PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let strings = std::str::from_utf8(opc.get_part(&shared).unwrap().blob()).unwrap();
    let sheet = std::str::from_utf8(opc.get_part(&tab).unwrap().blob()).unwrap();
    // Excel can save an in-cell LF as a literal CRLF, and a CR as _x000D_.
    let text = "AB\r\nCD\rEF_x000D_GH&#13;IJ";
    let edited = strings.replace("<t>Apples</t>", &format!("<t>{text}</t>"));
    let rows = sheet
        .replace(
            r#"<c r="A3" t="s"><v>7</v></c>"#,
            &format!(r#"<c r="A3" t="inlineStr"><is><t>{text}</t></is></c>"#),
        )
        .replace(
            r#"<c r="D2"><f>B2*C2</f><v>3.75</v></c>"#,
            &format!(r#"<c r="D2" t="str"><f>A2</f><v>{text}</v></c>"#),
        );
    opc.replace_part_payloads(vec![
        (shared, edited.into_bytes()),
        (tab, rows.into_bytes()),
    ])
    .unwrap();
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("breaks.xlsx");
    std::fs::write(&path, &bytes).unwrap();
    for file in [
        crate::open(&path).unwrap(),
        crate::open_bytes(bytes).unwrap(),
    ] {
        for cell in ["/Sheet1/A2", "/Sheet1/A3", "/Sheet1/D2"] {
            let node = file.get(cell).unwrap();
            assert_eq!(
                node.view().text().unwrap().as_deref(),
                Some("AB\nCD\nEF\rGH\rIJ"),
                "{cell}"
            );
        }
        let markdown = file.to_markdown().unwrap();
        assert_eq!(markdown.matches("AB<br>CD<br>EF<br>GH<br>IJ").count(), 3);
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn excel_control_escapes_and_manual_breaks_stay_inside_their_cell() {
    use litchi_markdown::TableStyle;
    use litchi_opc::{OpcPackage, PackURI};

    let source = std::fs::read(test_data(
        "microsoft-office/excel/excel-values-formulas-chart.xlsx",
    ))
    .unwrap();
    let mut opc = OpcPackage::from_bytes(&source, Default::default()).unwrap();
    let name = PackURI::new("/xl/sharedStrings.xml").unwrap();
    let strings = std::str::from_utf8(opc.get_part(&name).unwrap().blob()).unwrap();
    // Excel writes literal control characters and escaped-looking text
    // differently. An encoded CR immediately before LF makes one break.
    let edited = strings.replace(
        "<t>Apples</t>",
        "<t>A_x000D_B_x000B_C_x000D__x000A_D\u{2028}北_x000A__x000A_京_x005F_x000D_</t>",
    );
    opc.replace_part_payloads(vec![(name, edited.into_bytes())])
        .unwrap();
    let mut output = Vec::new();
    opc.write_to(&mut output).unwrap();
    let file = crate::open_bytes(output).unwrap();
    for style in [TableStyle::Markdown, TableStyle::MinimalHtml] {
        let options = MarkdownOptions::default().with_table_style(style);
        let markdown = file.to_markdown_with_options(&options).unwrap();
        assert!(
            markdown.contains("A<br>B<br>C<br>D<br>北<br><br>京"),
            "{markdown}"
        );
        assert!(!markdown.contains(['\r', '\x0b', '\u{2028}']));
        let literal = if style == TableStyle::Markdown {
            r"\_x000D\_"
        } else {
            "_x000D_"
        };
        assert!(markdown.contains(literal), "{markdown}");
    }
}

#[cfg(feature = "xlsx")]
#[test]
fn a_worksheet_chart_has_a_markdown_placeholder() {
    let file = crate::open(test_data(
        "microsoft-office/excel/excel-values-formulas-chart.xlsx",
    ))
    .unwrap();
    let markdown = file.to_markdown().unwrap();
    assert!(markdown.starts_with("# Sales chart\n\n![Chart]"));
    assert!(markdown.contains("# Sheet1\n\n| Item | Quantity | Unit price | Total | Category |"));
    assert_eq!(file.workbook().unwrap().to_markdown().unwrap(), markdown);
}

#[cfg(feature = "docx")]
#[test]
fn a_signed_file_renders_the_file_it_wraps() {
    let file = crate::open(test_data("poi/test-data/xmldsign/hello-world-signed.docx")).unwrap();
    let File::Signed(signed) = &file else {
        panic!("expected a signed file, got {file:?}");
    };
    let markdown = file.to_markdown().unwrap();
    assert!(!markdown.is_empty());
    assert_eq!(markdown, signed.file().to_markdown().unwrap());
}

#[cfg(any(
    feature = "doc",
    feature = "ppt",
    feature = "xls",
    feature = "encryption"
))]
#[test]
fn a_locked_file_is_refused_as_protected() {
    use std::io::Cursor;

    // An encrypted OOXML container: `EncryptionInfo` and an
    // `EncryptedPackage`, without any real key material.
    let mut writer = litchi_cfb::OleWriter::new();
    writer
        .create_stream(&["EncryptionInfo"], &[4, 0, 4, 0, 0x40, 0, 0, 0])
        .unwrap();
    writer
        .create_stream(
            &["EncryptedPackage"],
            &[8, 0, 0, 0, 0, 0, 0, 0, 1, 2, 3, 4, 5, 6, 7, 8],
        )
        .unwrap();
    let mut output = Cursor::new(Vec::new());
    writer.write_to(&mut output).unwrap();

    let file = crate::open_bytes(output.into_inner()).unwrap();
    assert!(matches!(file, File::Locked(_)), "{file:?}");
    let error = file
        .to_markdown()
        .expect_err("an encrypted file has no Markdown");
    assert_eq!(error.code(), Code::DocumentProtected, "{error:?}");
}

#[cfg(feature = "odt")]
#[test]
fn odt_list_markers_keep_writer_counters_and_custom_labels() {
    let file = crate::open(test_data("odf/odt/list-counters.fodt")).unwrap();
    let md = file.to_markdown().unwrap();
    for line in [
        "# I. Heading",
        "(C) Alpha",
        "More",
        "C.ii. Child",
        "C.ii.1: Grandchild",
        "C.iv. Fourth",
        "D.ii. Reset",
        "(E) Resume",
        "6. New style",
        "# V. Chapter",
        "## V.1. Section",
        "7. Seven",
        "8. Eight",
    ] {
        assert!(
            md.lines().any(|actual| actual == line),
            "{line:?} in {md:?}"
        );
    }
}

#[cfg(feature = "odt")]
#[test]
fn odt_nested_frames_keep_caption_and_table_without_metadata() {
    let file = crate::open(test_data("odf/odt/frame-content.fodt")).unwrap();
    let md = file.to_markdown().unwrap();
    assert!(
        md.starts_with("Host tail\n\nBefore after\n\nNested caption\n\nNext line\n\n"),
        "{md:?}"
    );
    assert!(md.contains("| West | East |"), "{md:?}");
    assert!(md.ends_with("End of frame\n\n"));
}

#[cfg(feature = "odt")]
#[test]
fn odt_markdown_formats_empty_field_and_table_displays() {
    let file = crate::open(test_data("odf/odt/uncached-values.fodt")).unwrap();
    let markdown = file.to_markdown().unwrap();
    assert!(markdown.contains(r"Day 2025\-04\-06"), "{markdown:?}");
    assert!(markdown.contains("| 9,876.50 | 12.5% |"), "{markdown:?}");
}

#[cfg(feature = "odt")]
#[test]
fn odt_deep_list_headings_remain_exportable_and_restarts_survive_commonmark() {
    let list = |items: &str| format!(r#"<text:list text:style-name="N">{items}</text:list>"#);
    let md = |body: &str| {
        let source = format!(
            r#"<office:document xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
        <office:styles><text:list-style style:name="N"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style></office:styles>
        <office:body><office:text>{body}<text:p>End</text:p></office:text></office:body></office:document>"#
        );
        crate::open_bytes(source.into_bytes())
            .unwrap()
            .to_markdown()
            .unwrap()
    };
    let first = "<text:list-item><text:p>One</text:p></text:list-item>";
    let second = "<text:list-item><text:p>Two</text:p></text:list-item>";
    for level in [7, 8, 9, 10] {
        let body = list(&format!(
            r#"<text:list-item><text:h text:outline-level="{level}">One</text:h></text:list-item>{second}"#
        ));
        assert_eq!(md(&body), "1. One\n\n2. Two\n\nEnd\n\n");
    }
    let body = list(&format!(
        r#"{first}{second}<text:list-item text:start-value="8"><text:p>Eight</text:p></text:list-item><text:list-item><text:p>Nine</text:p></text:list-item>"#
    ));
    assert_eq!(
        md(&body),
        "1. One\n\n2. Two\n\n8\\. Eight\n\n9. Nine\n\nEnd\n\n"
    );
    assert_eq!(
        md(&list(first).repeat(3)),
        "1. One\n\n1\\. One\n\n1. One\n\nEnd\n\n"
    );
    let nested = list(&format!(
        "<text:list-item><text:p>Outer</text:p>{}</text:list-item>{second}",
        list(&format!("{first}{second}"))
    ));
    assert_eq!(
        md(&nested),
        "1. Outer\n\n   1. One\n\n   2. Two\n\n2. Two\n\nEnd\n\n"
    );
    let children = list(&format!(
        r#"{first}<text:list-item text:start-value="7"><text:p>Seven</text:p></text:list-item><text:list-item><text:p>Eight</text:p></text:list-item>"#
    ));
    let nested = list(&format!(
        "<text:list-item><text:p>Outer</text:p>{children}</text:list-item>{second}"
    ));
    assert_eq!(
        md(&nested),
        "1. Outer\n\n   1. One\n\n   7\\. Seven\n\n   8. Eight\n\n2. Two\n\nEnd\n\n"
    );
    let table = format!(
        "<table:table><table:table-column/><table:table-row><table:table-cell>{}</table:table-cell></table:table-row></table:table>",
        list(&format!("{first}{second}"))
    );
    let result = md(&table);
    assert!(
        result.contains("One<br>2") && result.contains("Two"),
        "{result}"
    );
}

#[cfg(feature = "odt")]
#[test]
fn odt_nested_note_tables_keep_resumed_labels_in_paragraph_order() {
    let table = |cell: &str| {
        format!(
            "<table:table><table:table-column/><table:table-row><table:table-cell>{cell}</table:table-cell></table:table-row></table:table>"
        )
    };
    let markdown = |body: &str| {
        let xml = format!(
            r#"<office:document xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
        <office:styles><text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style></office:styles>
        <office:body><office:text>{body}</office:text></office:body></office:document>"#
        );
        crate::open_bytes(xml.into_bytes())
            .unwrap()
            .to_markdown()
            .unwrap()
    };
    let before = r#"<text:list xml:id="first" text:style-name="L"><text:list-item text:start-value="6"><text:p>Six</text:p></text:list-item></text:list>"#;
    for attr in [
        r#"text:continue-list="first""#,
        r#"text:continue-numbering="true""#,
    ] {
        let inner = format!(
            r#"<text:list text:style-name="L" {attr}><text:list-header><text:p>Heading</text:p></text:list-header><text:list-item><text:p>A<text:span>lph</text:span>a</text:p></text:list-item><text:list-item><text:p>Beta</text:p></text:list-item></text:list>"#
        );
        for nested in [table(&inner), table(&table(&inner))] {
            let outer = table(&format!(
                "<text:p>Outer</text:p>{nested}<text:p>Tail</text:p>"
            ));
            let body = format!(
                r#"<text:p>Host<text:note text:note-class="endnote"><text:note-citation>i</text:note-citation><text:note-body><text:p>Lead</text:p>{before}{outer}</text:note-body></text:note></text:p>"#
            );
            let md = markdown(&body);
            assert!(
                md.contains(r#"| Outer<br>Heading<br>7\. Alpha<br>8\. Beta<br>Tail |"#),
                "{md}"
            );
        }
    }
    assert_eq!(
        markdown(&table(&table("<text:p>Inner</text:p>"))),
        "| Inner |\n|----------|\n\n\n"
    );
    let controls = table(
        r#"<text:p>A<text:s/>B<text:s text:c="invalid"/>C<text:s text:c="1000001"/>D</text:p>"#,
    );
    assert!(markdown(&table(&controls)).contains("| A BCD |"));
    let nested = table("<text:p>One</text:p><text:p>Two</text:p>");
    let md = markdown(&table(&format!(
        "<text:p>Outer</text:p>{nested}<text:p>Tail</text:p>"
    )));
    assert!(md.contains("| Outer<br>One<br>Two<br>Tail |"), "{md}");
}

#[cfg(feature = "odt")]
fn nested_cell_markdown(
    inner: &str,
    before: &str,
    after: &str,
    depth: usize,
    note: bool,
) -> String {
    let table = |content: &str| {
        format!(
            "<table:table><table:table-column/><table:table-row><table:table-cell>{content}</table:table-cell></table:table-row></table:table>"
        )
    };
    let mut nested = inner.to_owned();
    for _ in 1..depth {
        nested = table(&nested);
    }
    let outer = table(&format!("{before}{nested}{after}"));
    let body = if note {
        format!(
            r#"<text:p>Host<text:note text:id="n" text:note-class="endnote"><text:note-citation>i</text:note-citation><text:note-body><text:p>Lead</text:p>{outer}</text:note-body></text:note></text:p>"#
        )
    } else {
        outer
    };
    odt_table_markdown(&body)
}

#[cfg(feature = "odt")]
fn odt_table_markdown(body: &str) -> String {
    let xml = format!(
        r#"<office:document xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
        <office:styles xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"><text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style></office:styles>
        <office:body><office:text>{body}</office:text></office:body></office:document>"#
    );
    let flat = litchi_odt::flat::Document::from_bytes(xml.as_bytes()).unwrap();
    let packed = flat.to_package().unwrap().to_bytes().unwrap();
    let md = crate::open_bytes(xml.into_bytes())
        .unwrap()
        .to_markdown()
        .unwrap();
    assert_eq!(
        md,
        crate::open_bytes(packed).unwrap().to_markdown().unwrap()
    );
    md
}

#[cfg(feature = "odt")]
#[test]
fn odt_row_wrappers_keep_list_headers_notes_and_continuations() {
    let note = r#"<text:note text:id="n" text:note-class="endnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>Head</text:p><text:list text:style-name="L"><text:list-item><text:p>Alpha</text:p></text:list-item><text:list-item><text:p>Beta</text:p></text:list-item></text:list></text:note-body></text:note>"#;
    let first = format!(
        r#"<table:table-row><table:table-cell><text:list text:style-name="L" xml:id="start"><text:list-header><text:p>Left{note}Right</text:p></text:list-header><text:list-item text:start-value="5"><text:p>First</text:p></text:list-item><text:list-item><text:p>Next</text:p></text:list-item></text:list></table:table-cell></table:table-row>"#
    );
    let last = r#"<table:table-row><table:table-cell><text:list text:style-name="L" text:continue-list="start"><text:list-item><text:p>After</text:p></text:list-item><text:list-item><text:p>Last</text:p></text:list-item></text:list></table:table-cell></table:table-row>"#;
    let table =
        |rows: &str| format!("<table:table><table:table-column/>{rows}{last}</table:table>");
    let direct = odt_table_markdown(&table(&first));
    assert_eq!(
        direct,
        "| LeftRight<br>Head<br>1\\. Alpha<br>2\\. Beta<br>5\\. First<br>6\\. Next |\n|----------|\n| 7\\. After<br>8\\. Last |\n\n\n"
    );
    for wrapper in ["table-header-rows", "table-rows", "table-row-group"] {
        let rows = format!(
            r#"<t:{wrapper} xmlns:t="urn:oasis:names:tc:opendocument:xmlns:table:1.0">{first}</t:{wrapper}>"#
        );
        assert_eq!(odt_table_markdown(&table(&rows)), direct);
    }
}

#[cfg(feature = "odt")]
#[test]
fn odt_header_and_direct_rows_keep_text_after_inline_runs_in_order() {
    for suffix in ["Right", "<![CDATA[Right]]>", "&#82;ight"] {
        let row = format!(
            "<table:table-row><table:table-cell><text:p><text:span>Text</text:span>{suffix}</text:p></table:table-cell></table:table-row>"
        );
        for rows in [
            row.clone(),
            format!("<table:table-header-rows>{row}</table:table-header-rows>"),
        ] {
            let table = format!("<table:table><table:table-column/>{rows}</table:table>");
            assert_eq!(
                odt_table_markdown(&table),
                "| TextRight |\n|----------|\n\n\n"
            );
        }
    }
}

#[cfg(feature = "odt")]
#[test]
fn odt_grouped_rows_keep_nested_tables_in_their_own_cells() {
    let data = r#"<table:table><table:table-column/><table:table-column/>
        <table:table-header-rows><table:table-row>
        <table:table-cell><text:p>First</text:p></table:table-cell>
        <table:table-cell><text:p>Second</text:p></table:table-cell>
        </table:table-row></table:table-header-rows>
        <table:table-row-group><table:table-row-group><table:table-rows>
        <table:table-row><table:table-cell><text:p>A<text:span>lph</text:span>a</text:p>
        <table:table><table:table-column/><table:table-header-rows>
        <table:table-row><table:table-cell><text:p>Inner</text:p></table:table-cell></table:table-row>
        </table:table-header-rows></table:table><text:p>Tail</text:p></table:table-cell>
        <table:table-cell><text:p><text:span>Text</text:span>Right</text:p></table:table-cell>
        </table:table-row></table:table-rows></table:table-row-group></table:table-row-group>
        <table:table-row><table:table-cell><text:p>Last</text:p></table:table-cell>
        <table:table-cell><text:p>End</text:p></table:table-cell></table:table-row>
        </table:table>"#;
    assert_eq!(
        odt_table_markdown(data),
        "| First | Second |\n|----------|----------|\n| Alpha<br>Inner<br>Tail | TextRight |\n| Last | End |\n\n\n"
    );
}

#[cfg(feature = "odt")]
#[test]
fn nested_odt_cell_keeps_inline_runs_and_controls_on_both_sides() {
    let before = r#"<text:p>A<text:span>lph</text:span>a<text:s text:c="2"/>A&amp;B<text:line-break/>C<text:tab/>D</text:p>"#;
    let after = r#"<text:p><text:span>Start</text:span>End<text:s/>X<text:line-break/>Y</text:p>"#;
    for depth in [2, 3] {
        for note in [false, true] {
            let md = nested_cell_markdown("<text:p>Inner</text:p>", before, after, depth, note);
            assert!(
                md.contains("| Alpha  A") && md.contains("B<br>C\tD<br>Inner<br>StartEnd X<br>Y |"),
                "{md}"
            );
        }
    }
}

#[cfg(feature = "odt")]
#[test]
fn nested_odt_cell_separates_explicit_breaks_from_paragraph_boundaries() {
    for depth in [2, 3] {
        for note in [false, true] {
            let early = "<text:p><text:line-break/>Beta</text:p>";
            for (before, expected) in [
                ("", "| <br>Beta<br>Last |"),
                ("<text:p>First</text:p>", "| First<br><br>Beta<br>Last |"),
            ] {
                let md = nested_cell_markdown(early, before, "<text:p>Last</text:p>", depth, note);
                assert!(md.contains(expected), "{md}");
                let empty = nested_cell_markdown(
                    "<text:p/><text:p>Beta</text:p>",
                    before,
                    "<text:p>Last</text:p>",
                    depth,
                    note,
                );
                assert_eq!(md, empty);
            }
        }
    }
}

#[cfg(feature = "odt")]
#[test]
fn nested_odt_cells_show_frame_paragraphs_without_drawing_metadata() {
    let caption = r#"<d:frame xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
        <svg:title>Title</svg:title><d:text-box><text:p>Caption</text:p></d:text-box>
        <svg:desc>Metadata</svg:desc></d:frame>"#;
    for depth in [2, 3] {
        let bare = format!("<text:p>\n  {caption}\n</text:p>");
        let md = nested_cell_markdown(&bare, "", "", depth, false);
        assert!(md.contains("| Caption |"), "{md}");
        let inner = format!("<text:p>Figure{caption}Tail</text:p>");
        let nested = caption.replace("<text:p>Caption</text:p>", &inner);
        let host = format!("<text:p>West{nested}East</text:p>");
        let md = nested_cell_markdown(&host, "", "", depth, false);
        assert!(md.contains("| WestEast<br>FigureTail<br>Caption |"), "{md}");
        assert!(!md.contains("Metadata") && !md.contains("Title"));
        let list = caption.replace("<text:p>Caption</text:p>",r#"<text:list text:style-name="L"><text:list-item><text:p>First</text:p></text:list-item><text:list-item><text:p>Second</text:p></text:list-item></text:list>"#);
        let p = format!("<text:p>{list}</text:p>");
        let md = nested_cell_markdown(&p, &p, &p, depth, false);
        let pair = r#"1\. First<br>2\. Second"#;
        assert!(
            md.contains(&format!("| {pair}<br>{pair}<br>{pair} |")),
            "{md}"
        );
    }
}

#[cfg(feature = "odt")]
#[test]
fn odt_frame_anchors_keep_explicit_spacing_and_ignore_indentation() {
    let frame = r#"<d:frame xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"><d:text-box><text:p>Caption</text:p></d:text-box></d:frame>"#;
    for (anchor, expected) in [
        ("<text:tab/>", "&#9;"),
        (r#"<text:s text:c="4"/>"#, "&#32;   "),
        ("&#160;", "&#160;"),
    ] {
        let cell = format!("<text:p>{anchor}{frame}</text:p>");
        let md = nested_cell_markdown(&cell, "", "", 2, false);
        assert!(
            md.starts_with(&format!("| {expected}<br>Caption |")),
            "{md:?}"
        );
    }
    let saved = format!("<text:p>{frame}<text:s/></text:p>");
    let md = nested_cell_markdown(&saved, "", "", 2, false);
    assert!(md.starts_with("| &#32;<br>Caption |"), "{md:?}");
    for depth in 1..=3 {
        for (anchor, visible) in [
            ("  ", ""),
            ("\n  \t", ""),
            ("<text:tab/>", "\t<br>"),
            (r#"<text:s text:c="4"/>"#, "    <br>"),
            ("&#160;", "\u{a0}<br>"),
            ("\u{a0}", "\u{a0}<br>"),
            ("<text:line-break/>", "<br><br>"),
        ] {
            let cell = format!(
                "<text:p>Start</text:p><text:p>{anchor}{frame}</text:p><text:p>Stop</text:p>"
            );
            let md = nested_cell_markdown(&cell, "", "", depth, false);
            assert!(
                md.contains(&format!("| Start<br>{visible}Caption<br>Stop |")),
                "{md:?}"
            );
        }
    }
}

#[cfg(feature = "odt")]
#[test]
fn nested_odt_cells_resume_endnote_hosts_before_the_note_body() {
    let note = r#"<text:note text:id="one" text:note-class="endnote"><text:note-citation>i</text:note-citation><text:note-body><text:p>Lead</text:p><text:list text:style-name="L"><text:list-item><text:p>Alpha</text:p></text:list-item><text:list-item><text:p>Beta</text:p></text:list-item></text:list></text:note-body></text:note>"#;
    let p = format!("<text:p>Left<text:span>In{note}side</text:span>Right</text:p>");
    let projected = r#"LeftInsideRight<br>Lead<br>1\. Alpha<br>2\. Beta"#;
    let center = "<text:p>Center</text:p>";
    for depth in [2, 3] {
        for (inner, before, after, expected) in [
            (p.as_str(), "", "", projected.to_owned()),
            (center, p.as_str(), "", format!("{projected}<br>Center")),
            (center, "", p.as_str(), format!("Center<br>{projected}")),
        ] {
            let md = nested_cell_markdown(inner, before, after, depth, false);
            assert!(md.contains(&format!("| {expected} |")), "{md}");
        }
    }
    let other = note.replace("one", "two").replace("Alpha", "Gamma");
    let host = format!("<text:p>A{note}B{other}C</text:p>");
    let md = nested_cell_markdown(&host, "", "", 2, false);
    assert!(
        md.contains(r#"| ABC<br>Lead<br>1\. Alpha<br>2\. Beta<br>Lead<br>1\. Gamma<br>2\. Beta |"#),
        "{md}"
    );
}
#[cfg(feature = "odt")]
fn odt_rows(rows: &str) -> String {
    odt_table_markdown(&format!(
        r#"<table:table><table:table-column table:number-columns-repeated="3"/>{rows}</table:table>"#
    ))
}

#[cfg(feature = "odt")]
#[test]
fn odt_repeated_headers_preserve_body_columns() {
    let row = r#"<table:table-row table:number-rows-repeated="2"><table:table-cell><text:p>A</text:p></table:table-cell><table:table-cell><text:p>B</text:p></table:table-cell><table:table-cell><text:p>C</text:p></table:table-cell></table:table-row>"#;
    for (value, label) in [("<text:span>North</text:span>", "North"), ("", "")] {
        let header = format!(
            r#"<table:table-row><table:table-cell table:number-columns-repeated="2"><text:p>{value}</text:p></table:table-cell><table:table-cell><text:p>Third</text:p></table:table-cell></table:table-row>"#
        );
        for wrapper in ["table-header-rows", "table-rows", "table-row-group"] {
            let md = odt_rows(&format!("<table:{wrapper}>{header}</table:{wrapper}>{row}"));
            assert_eq!(
                md,
                format!(
                    "| {label} | {label} | Third |\n|----------|----------|----------|\n| A | B | C |\n| A | B | C |\n\n\n"
                )
            );
        }
    }
    let short = "<table:table-row><table:table-cell><text:p>First</text:p></table:table-cell></table:table-row>";
    let md = odt_rows(&format!("{short}{row}"));
    assert!(md.starts_with("| First |  |  |\n|----------|----------|----------|"));
}

#[cfg(feature = "odt")]
#[test]
fn odt_table_repeat_products_cannot_amplify_unboundedly() {
    for count in ["1000000", "18446744073709551615", "0", "invalid"] {
        let md = odt_rows(&format!(
            r#"<table:table-row table:number-rows-repeated="{count}"><table:table-cell table:number-columns-repeated="{count}"><text:p>Single</text:p></table:table-cell></table:table-row>"#
        ));
        assert_eq!(md, "| Single |\n|----------|\n\n\n");
    }
}

#[cfg(feature = "odt")]
#[test]
fn odt_vertical_and_rectangular_merges_keep_covered_positions() {
    for (first, covered, span) in [
        (
            r#"<table:table-cell table:number-rows-spanned="2"><text:p>N</text:p></table:table-cell><table:table-cell><text:p>Two</text:p></table:table-cell>"#,
            "<table:covered-table-cell/><table:table-cell><text:p>Next</text:p></table:table-cell>",
            r#"<th rowspan="2">N</th><th>Two</th>"#,
        ),
        (
            r#"<table:table-cell table:number-rows-spanned="2" table:number-columns-spanned="2"><text:p>N</text:p></table:table-cell><table:covered-table-cell/>"#,
            r#"<table:covered-table-cell table:number-columns-repeated="2"/>"#,
            r#"<th colspan="2" rowspan="2">N</th>"#,
        ),
    ] {
        let md = odt_rows(&format!(
            "<table:table-header-rows><table:table-row>{first}<table:table-cell><text:p>Third</text:p></table:table-cell></table:table-row></table:table-header-rows><table:table-row>{covered}<table:table-cell><text:p>Tail</text:p></table:table-cell></table:table-row>"
        ));
        let next = if covered.contains("Next") {
            "<td>Next</td>"
        } else {
            ""
        };
        assert_eq!(
            md,
            format!("<table><tr>{span}<th>Third</th></tr><tr>{next}<td>Tail</td></tr></table>\n\n")
        );
    }
}

#[cfg(feature = "odt")]
#[test]
fn odt_direct_cells_keep_word_and_paragraph_separators() {
    for (separator, expected) in [
        (" ", " "),
        ("<text:s/>", " "),
        ("<text:tab/>", "\t"),
        ("<text:line-break/>", "<br>"),
        ("</text:p><text:p>", "<br>"),
        ("<![CDATA[ ]]>", " "),
        ("<text:span> </text:span>", " "),
    ] {
        let xml = format!(
            "<text:p><text:span>New</text:span>{separator}<text:span>York</text:span></text:p>"
        );
        let md = nested_cell_markdown(&xml, "", "", 1, false);
        assert_eq!(md, format!("| New{expected}York |\n|----------|\n\n\n"));
    }
}

#[cfg(feature = "odt")]
#[test]
fn odt_cell_text_protects_both_edges_from_gfm_trimming() {
    for depth in 1..=3 {
        for (control, expected) in [
            (r#"<text:s text:c="2"/>"#, "&#32; First Last &#32;"),
            ("<text:tab/>", "&#9;First Last&#9;"),
            ("&#160;", "&#160;First Last&#160;"),
            ("&#x202f;", "&#8239;First Last&#8239;"),
        ] {
            let xml = format!("<text:p>{control}First Last{control}</text:p>");
            let md = nested_cell_markdown(&xml, "", "", depth, false);
            assert!(md.starts_with(&format!("| {expected} |")), "{md:?}");
        }
    }
}

#[cfg(feature = "odt")]
#[test]
fn repeated_nested_cells_stay_between_the_host_paragraphs() {
    let inner = r#"<table:table><table:table-column table:number-columns-repeated="3"/><table:table-rows>
        <table:table-row table:number-rows-repeated="2">
        <table:table-cell table:number-columns-repeated="2"><text:p>A<text:s/>B</text:p></table:table-cell>
        <table:table-cell><text:p>Tail</text:p></table:table-cell>
        </table:table-row></table:table-rows></table:table>"#;
    let md = nested_cell_markdown(
        inner,
        "<text:p>Before</text:p>",
        "<text:p>After</text:p>",
        1,
        false,
    );
    assert_eq!(
        md,
        "| Before<br>A B<br>A B<br>Tail<br>A B<br>A B<br>Tail<br>After |\n|----------|\n\n\n"
    );
}

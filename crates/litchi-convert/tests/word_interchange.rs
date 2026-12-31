//! Word family interchange at its byte and file entry points.

#![cfg(all(feature = "odt", feature = "rtf"))]

use litchi_convert::{
    Category, Error, FileFormat as F, Limits, OnLoss, Options, convert, convert_file,
};
use litchi_docx::{
    Package,
    compose::{self, Block, Document, Inline, VerticalMerge},
};

const PREFIX: &str = r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
 xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
 xmlns:c="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
 xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
 xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:x="http://www.w3.org/1999/xlink" o:mimetype="application/vnd.oasis.opendocument.text" o:version="1.3">"#;

fn source() -> Vec<u8> {
    format!(r#"{PREFIX}
<o:styles><s:style s:name="Base" s:family="paragraph"><s:text-properties f:font-weight="bold"/></s:style>
<s:style s:name="Letter" s:family="paragraph" s:parent-style-name="Base"/></o:styles>
<o:automatic-styles><s:style s:name="P1" s:family="paragraph" s:parent-style-name="Letter" s:master-page-name="Default"><s:paragraph-properties f:margin-left="0.5in"/></s:style>
<s:style s:name="Char" s:family="text"><s:text-properties f:font-style="italic"/></s:style>
<s:style s:name="W" s:family="table-column"><s:table-column-properties s:column-width="1in"/></s:style>
<s:page-layout s:name="Page"><s:page-layout-properties f:page-width="11in" f:page-height="8.5in" s:print-orientation="landscape"/></s:page-layout></o:automatic-styles>
<o:master-styles><s:master-page s:name="Default" s:page-layout-name="Page"><s:header><t:p>Header</t:p></s:header></s:master-page></o:master-styles>
<o:body><o:text><t:p t:style-name="P1">Opening <o:annotation o:name="review"><dc:creator>Ada</dc:creator><t:p>Comment body</t:p></o:annotation><t:span t:style-name="Char">range</t:span></t:p>
<t:p>ends<o:annotation-end o:name="review"/> here<t:note t:note-class="footnote"><t:note-citation>1</t:note-citation><t:note-body><t:p>Note body</t:p></t:note-body></t:note>
<d:frame t:anchor-type="as-char" v:width="1in" v:height="1in"><d:image><o:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aRZkAAAAASUVORK5CYII=</o:binary-data></d:image></d:frame></t:p>
<c:table><c:table-column c:style-name="W" c:number-columns-repeated="2"/><c:table-row><c:table-cell c:number-columns-spanned="2"><t:p>Wide</t:p></c:table-cell><c:covered-table-cell/></c:table-row><c:table-row><c:table-cell c:number-rows-spanned="2"><t:p>Tall</t:p></c:table-cell><c:table-cell><t:p>Upper</t:p></c:table-cell></c:table-row><c:table-row><c:covered-table-cell/><c:table-cell><t:p>Lower</t:p></c:table-cell></c:table-row></c:table>
<t:p>Last</t:p></o:text></o:body></o:document>"#).into_bytes()
}

fn convert_as(bytes: &[u8], target: F) -> Vec<u8> {
    convert(bytes, target, &Options::new())
        .unwrap_or_else(|e| panic!("{target:?}: {e:?}"))
        .output
}
fn reopen(bytes: &[u8]) -> Document {
    compose::read(&Package::from_bytes(bytes).unwrap())
        .unwrap()
        .0
}
fn texts(blocks: &[Block]) -> Vec<String> {
    let mut out = Vec::new();
    for b in blocks {
        match b {
            Block::Paragraph(p) => out.push(
                p.inlines
                    .iter()
                    .filter_map(|v| match v {
                        Inline::Text { text, .. } => Some(text.as_str()),
                        _ => None,
                    })
                    .collect(),
            ),
            Block::Table(t) => {
                for row in &t.rows {
                    for cell in &row.cells {
                        out.extend(texts(&cell.blocks));
                    }
                }
            },
        }
    }
    out
}

#[test]
fn flat_odt_preserves_style_inheritance_ranges_and_grid() {
    let d = reopen(&convert_as(&source(), F::Docx));
    let Block::Paragraph(first) = &d.body[0] else {
        panic!("first body paragraph");
    };
    let style = &d.styles[first.props.style.unwrap()];
    assert_eq!(style.name, "Letter");
    assert_eq!(d.styles[style.based_on.unwrap()].run.bold, Some(true));
    assert_eq!(first.props.indent_left, Some(720));
    assert!(first.inlines.iter().any(
        |v| matches!(v,Inline::Text{text,props} if text=="range" && props.italic==Some(true))
    ));
    assert!(
        first
            .inlines
            .iter()
            .any(|v| matches!(v, Inline::CommentStart { index: 0 }))
    );
    let Block::Paragraph(second) = &d.body[1] else {
        panic!("second body paragraph");
    };
    let end = second
        .inlines
        .iter()
        .position(|v| matches!(v, Inline::CommentEnd { index: 0 }))
        .unwrap();
    assert!(matches!(
        second.inlines[end + 1],
        Inline::CommentReference { index: 0, .. }
    ));
    assert_eq!(d.comments[0].author, "Ada");
    assert_eq!(texts(&d.comments[0].blocks), ["Comment body"]);
    assert_eq!(texts(&d.footnotes[0].blocks), ["Note body"]);
    let Block::Table(table) = &d.body[2] else {
        panic!("body table");
    };
    assert_eq!(table.grid, [1440, 1440]);
    assert_eq!(table.rows[0].cells.len(), 1);
    assert_eq!(table.rows[0].cells[0].props.grid_span, 2);
    assert_eq!(
        table.rows[1].cells[0].props.vertical_merge,
        Some(VerticalMerge::Restart)
    );
    assert_eq!(
        table.rows[2].cells[0].props.vertical_merge,
        Some(VerticalMerge::Continue)
    );
    assert_eq!(d.images.len(), 1);
    assert_eq!(d.sections[0].props.page_width, 15840);
    assert_eq!(
        texts(d.sections[0].headers.default.as_ref().unwrap()),
        ["Header"]
    );
}

#[test]
fn word_interchange_reopens_and_compares_stories() {
    let original = convert_as(&source(), F::Docx);
    let expected = reopen(&original);
    for target in [F::Odt, F::Rtf, F::Doc] {
        let encoded = convert_as(&original, target);
        let result = reopen(&convert_as(&encoded, F::Docx));
        // Binary Word represents a boundary after this merged table with an
        // extra empty paragraph. Allow exactly that boundary on the DOC path.
        let normalized = |mut body: Vec<Block>| {
            if target == F::Doc
                && matches!(body.get(2), Some(Block::Table(_)))
                && let Some(Block::Paragraph(p)) = body.get(3)
                && p.inlines.is_empty()
            {
                body.remove(3);
            }
            body
        };
        let body = normalized(result.body.clone());
        assert_eq!(texts(&body), texts(&expected.body), "{target:?}");
        assert_eq!(body.len(), expected.body.len(), "{target:?}");
        assert_eq!(result.images.len(), 1, "{target:?}");
        assert_eq!(
            texts(&result.footnotes[0].blocks),
            texts(&expected.footnotes[0].blocks),
            "{target:?}"
        );
        assert_eq!(
            texts(&result.comments[0].blocks),
            texts(&expected.comments[0].blocks),
            "{target:?}"
        );
        // Style identifiers are format-local. A writer can introduce built-in
        // styles. Compare the referenced paragraph's display name.
        let Block::Paragraph(p) = &result.body[0] else {
            panic!("opening paragraph");
        };
        assert_eq!(
            result.styles[p.props.style.unwrap()].name,
            "Letter",
            "{target:?}"
        );
        let by_odt = if target == F::Odt {
            encoded
        } else {
            convert_as(&encoded, F::Odt)
        };
        let again = reopen(&convert_as(&by_odt, F::Docx));
        assert_eq!(
            texts(&normalized(again.body)),
            texts(&expected.body),
            "{target:?} through ODT"
        );
    }
}

#[test]
fn doc_and_docx_round_trip_through_odt_and_rtf_in_both_directions() {
    let flat = format!(
        "{PREFIX}<o:body><o:text><t:p>First</t:p><t:p>Second</t:p></o:text></o:body></o:document>"
    );
    let original = convert_as(flat.as_bytes(), F::Docx);
    for word in [F::Doc, F::Docx] {
        for interchange in [F::Odt, F::Rtf] {
            for (source, through) in [(word, interchange), (interchange, word)] {
                let start = if source == F::Docx {
                    original.clone()
                } else {
                    convert_as(&original, source)
                };
                let middle = convert_as(&start, through);
                let round_trip = convert_as(&middle, source);
                let docx = if source == F::Docx {
                    round_trip
                } else {
                    convert_as(&round_trip, F::Docx)
                };
                assert_eq!(
                    texts(&reopen(&docx).body),
                    ["First", "Second"],
                    "{source:?} through {through:?}"
                );
            }
        }
    }
}

#[test]
fn rtf_field_state_and_variables_are_reported_before_replacing_a_file() {
    let temp = tempfile::tempdir().unwrap();
    let dest = temp.path().join("existing.docx");
    let input = temp.path().join("source.rtf");
    for source in [
        include_bytes!("../../../test-data/rtf/typed_hyperlinks_and_references.rtf").as_slice(),
        include_bytes!(
            "../../../test-data/libreoffice-core/sw/qa/extras/rtfimport/data/tdf169298.rtf"
        )
        .as_slice(),
    ] {
        let output = convert(source, F::Docx, &Options::new()).unwrap();
        assert!(output.report.findings_in(Category::Fields).next().is_some());
        std::fs::write(&input, source).unwrap();
        std::fs::write(&dest, b"existing contents").unwrap();
        assert!(matches!(
            convert_file(&input, &dest, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
        assert_eq!(std::fs::read(&dest).unwrap(), b"existing contents");
    }
}

#[test]
fn strict_conversion_refuses_each_new_pair_before_publication() {
    let temp = tempfile::tempdir().unwrap();
    let flat = format!(
        "{PREFIX}<o:body><o:text><t:p><t:ruby><t:ruby-base>ruby</t:ruby-base><t:ruby-text>reading</t:ruby-text></t:ruby></t:p></o:text></o:body></o:document>"
    );
    let docx = compose::write(&Document {
        body: vec![Block::Paragraph(compose::Paragraph {
            inlines: vec![Inline::Equation {
                latex: "a+".repeat(802) + "x",
                props: Default::default(),
            }],
            ..Default::default()
        })],
        ..Default::default()
    })
    .unwrap()
    .package
    .to_bytes()
    .unwrap();
    let binary = include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.doc");
    let strict = Options::new().on_loss(OnLoss::Fail);
    for (name, input, targets) in [
        ("input.fodt", flat.as_bytes(), &["doc", "docx", "rtf"][..]),
        (
            "input.rtf",
            br"{\rtf1\ansi alpha{\*\unknownabc payload}omega}",
            &["doc", "docx", "odt"][..],
        ),
        ("input.docx", &docx[..], &["rtf"][..]),
        ("input.doc", &binary[..], &["rtf"][..]),
    ] {
        let src = temp.path().join(name);
        std::fs::write(&src, input).unwrap();
        for to in targets {
            let dest = temp.path().join(format!("output.{to}"));
            let result = convert_file(&src, &dest, &strict);
            assert!(
                matches!(result, Err(Error::LossRefused { .. })),
                "{name} to {to}: {result:?}"
            );
            assert!(!dest.exists());
        }
    }
}

#[test]
fn tables_and_explicit_spaces_use_bounded_expansion() {
    let assert_odt_limit = |xml: &str, target| {
        let result = convert(xml.as_bytes(), target, &Options::new());
        assert!(
            matches!(
                result,
                Err(Error::Read {
                    format: F::Odt,
                    source: litchi_convert::LeafError::Odf(litchi_odf_common::Error::Limit { .. }),
                })
            ),
            "{result:?}"
        );
    };
    let xml = format!(
        r#"{PREFIX}<o:body><o:text><t:p>a<t:s t:c="1000000000"/>b</t:p></o:text></o:body></o:document>"#
    );
    assert_odt_limit(&xml, F::Docx);
    // Each run of spaces is within the text bound; together they are not.
    let spaces = format!(
        r#"{PREFIX}<o:body><o:text><t:p>{}</t:p></o:text></o:body></o:document>"#,
        r#"a<t:s t:c="1048576"/>"#.repeat(17)
    );
    assert_odt_limit(&spaces, F::Rtf);
    // Repeated rows of empty cells are charged with the paragraph each cell holds.
    let rows = format!(
        r#"{PREFIX}<o:body><o:text><c:table><c:table-row c:number-rows-repeated="1048576"><c:table-cell c:number-columns-repeated="1000"/></c:table-row></c:table></o:text></o:body></o:document>"#
    );
    assert_odt_limit(&rows, F::Docx);
    let docx = convert_as(&source(), F::Docx);
    assert!(matches!(
        convert(
            &docx,
            F::Rtf,
            &Options::new().limits(Limits::new().max_output_bytes(32))
        ),
        Err(Error::LimitExceeded { .. })
    ));
    let output = convert(&source(), F::Docx, &Options::new()).unwrap();
    let mut comments = output.report.findings_in(Category::Comments);
    assert_eq!(
        comments.next().unwrap().reason,
        litchi_convert::Reason::UnverifiedRendering
    );
    assert!(comments.next().is_none());
}

#[test]
fn office_word_documents_publish_reopenable_rtf() {
    let dir = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/word");
    let mut failures = Vec::new();
    for entry in std::fs::read_dir(dir).unwrap() {
        let path = entry.unwrap().path();
        if !matches!(
            path.extension().and_then(|v| v.to_str()),
            Some("doc" | "docx")
        ) || path.file_stem().unwrap() == "word-encrypted"
        {
            continue;
        }
        let input = std::fs::read(&path).unwrap();
        match convert(&input, F::Rtf, &Options::new()) {
            Ok(output) => {
                litchi_rtf::Package::from_bytes(&output.output).unwrap();
            },
            Err(e) => failures.push((path.file_name().unwrap().to_owned(), format!("{e:?}"))),
        }
    }
    assert!(failures.is_empty(), "{failures:#?}");
}

#[test]
fn nested_rtf_fields_keep_their_cached_results() {
    let bytes=br#"{\rtf1\ansi {\field{\*\fldinst TOC}{\fldrslt Chapter {\field{\*\fldinst PAGEREF here}{\fldrslt 7}}}}}"#;
    let d = reopen(&convert_as(bytes, F::Docx));
    assert_eq!(texts(&d.body), ["Chapter 7"]);
}

#[test]
fn templates_use_the_content_mime_type_and_preserve_the_body() {
    use litchi_odf_common::core::writer::PackageWriter;
    let mut pkg = PackageWriter::new(Default::default());
    pkg.set_mimetype("application/vnd.oasis.opendocument.text-template")
        .unwrap();
    pkg.add_file("content.xml", br#"<o:document-content xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" o:version="1.3"><o:body><o:text><t:p>Template</t:p></o:text></o:body></o:document-content>"#).unwrap();
    let result = reopen(&convert_as(&pkg.finish_to_bytes().unwrap(), F::Docx));
    assert_eq!(texts(&result.body), ["Template"]);
}

#[test]
fn lists_fields_revisions_bookmarks_and_math_keep_their_positions() {
    use compose::{LevelText, RevisionKind};
    let xml = format!(
        r##"{PREFIX}<o:styles><t:list-style s:name="Number"><t:list-level-style-number t:level="1" s:num-format="i" s:num-prefix="(" s:num-suffix=")"/></t:list-style></o:styles>
<o:body><o:text><t:tracked-changes><t:changed-region t:id="edit"><t:insertion><o:change-info><dc:creator>Ada</dc:creator></o:change-info></t:insertion></t:changed-region></t:tracked-changes>
<t:list t:style-name="Number"><t:list-item><t:p><t:bookmark-start t:name="anchor"/><t:change-start t:change-id="edit"/>Inserted<t:change-end t:change-id="edit"/><t:bookmark-end t:name="anchor"/></t:p></t:list-item></t:list>
<t:p><t:a x:href="#anchor">jump</t:a><t:s/><t:page-number>7</t:page-number><d:frame t:anchor-type="as-char"><d:object><math xmlns="http://www.w3.org/1998/Math/MathML"><mfrac><mi>x</mi><mn>2</mn></mfrac></math></d:object></d:frame></t:p></o:text></o:body></o:document>"##
    );
    let d = reopen(&convert_as(xml.as_bytes(), F::Docx));
    let Block::Paragraph(p) = &d.body[0] else {
        panic!("list paragraph");
    };
    let numbering = p.props.numbering.unwrap();
    let definition = d.numbering.instances[numbering.instance.unwrap()].definition;
    let level = &d.numbering.definitions[definition].levels[0];
    assert_eq!(level.format.0, 2);
    assert_eq!(
        level.text,
        [
            LevelText::Literal("(".into()),
            LevelText::Level(0),
            LevelText::Literal(")".into())
        ]
    );
    assert!(p.inlines.iter().any(|v|matches!(v,Inline::Text{text,props} if text=="Inserted" && props.revision.as_ref().is_some_and(|r|r.kind==RevisionKind::Inserted && r.author=="Ada"))));
    assert!(
        p.inlines
            .iter()
            .any(|v| matches!(v,Inline::BookmarkStart{name,..} if name=="anchor"))
    );
    let Block::Paragraph(p) = &d.body[1] else {
        panic!("fields and equation paragraph");
    };
    let codes: Vec<_> = p
        .inlines
        .iter()
        .filter_map(|v| {
            if let Inline::FieldCode { code, .. } = v {
                Some(code.as_str())
            } else {
                None
            }
        })
        .collect();
    assert!(
        codes
            .iter()
            .any(|s| s.contains("HYPERLINK") && s.contains("anchor"))
    );
    assert!(codes.iter().any(|s| s.trim() == "PAGE"));
    assert!(
        p.inlines
            .iter()
            .any(|v| matches!(v,Inline::Text{text,..} if text=="7"))
    );
    assert!(p.inlines.iter().any(
        |v| matches!(v,Inline::Equation{latex,..} if latex.contains('x') && latex.contains('2'))
    ));
}

#[test]
fn doc_equation_after_a_table_is_inserted_in_its_own_paragraph() {
    let source = include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/parts.odt");
    let binary = convert_as(source, F::Doc);
    let pkg = litchi_doc::Package::from_bytes(&binary).unwrap();
    let doc = pkg.document();
    let paragraphs: Vec<_> = doc
        .body_blocks()
        .unwrap()
        .elements()
        .unwrap()
        .into_iter()
        .filter_map(|el| {
            let litchi_doc::Element::Paragraph(p) = el else {
                return None;
            };
            Some((
                p.text().unwrap().to_owned(),
                p.runs()
                    .unwrap()
                    .iter()
                    .filter(|r| r.has_mtef_equation())
                    .count(),
            ))
        })
        .collect();
    assert!(
        paragraphs
            .iter()
            .any(|(text, n)| text.contains("Formula") && *n == 2),
        "{paragraphs:?}"
    );
}

#[test]
fn rtf_resets_table_state_before_sections_and_retains_header_picture_bytes() {
    let mut d = reopen(&convert_as(&source(), F::Docx));
    let picture = d
        .body
        .iter()
        .find_map(|block| {
            let Block::Paragraph(p) = block else {
                return None;
            };
            p.inlines
                .iter()
                .find(|i| matches!(i, Inline::Picture(_)))
                .cloned()
        })
        .unwrap();
    let last = d.sections[0].clone();
    d.sections[0].end = 3;
    d.sections[0].headers.default = Some(vec![Block::Paragraph(compose::Paragraph {
        inlines: vec![picture],
        ..Default::default()
    })]);
    d.sections.push(last);
    let input = compose::write(&d).unwrap().package.to_bytes().unwrap();
    let result = convert(&input, F::Rtf, &Options::new()).unwrap();
    assert!(
        result
            .output
            .windows(4)
            .filter(|w| *w == b"\x89PNG")
            .count()
            >= 2
    );
    assert!(result.report.findings_in(Category::Images).count() > 0);
    let package = litchi_rtf::Package::from_bytes(&result.output).unwrap();
    assert_eq!(package.sections().len(), 2);
    assert!(package.text().contains("Last"));
}

#[test]
fn unrepresentable_field_targets_keep_only_the_cached_display() {
    let rtf = br#"{\rtf1\ansi {\field{\*\fldinst HYPERLINK "page\u0?name"}{\fldrslt Visible}}}"#;
    let result = convert(rtf, F::Docx, &Options::new()).unwrap();
    let d = reopen(&result.output);
    assert_eq!(texts(&d.body), ["Visible"]);
    let Block::Paragraph(p) = &d.body[0] else {
        panic!("field paragraph");
    };
    assert!(
        !p.inlines
            .iter()
            .any(|i| matches!(i, Inline::FieldCode { .. }))
    );
    assert!(
        result
            .report
            .findings()
            .iter()
            .any(|f| f.reason == litchi_convert::Reason::CachedValueOnly)
    );
}

#[test]
fn nested_notes_keep_both_texts_and_use_main_story_references() {
    let input = include_bytes!("../../../test-data/odf/odt/note-nested.fodt");
    let result = convert(input, F::Docx, &Options::new()).unwrap();
    assert!(
        result
            .report
            .findings_in(Category::FootnotesEndnotes)
            .count()
            > 0
    );
    let d = reopen(&result.output);
    assert_eq!(d.footnotes.len(), 2);
    let Block::Paragraph(p) = &d.body[0] else {
        panic!("main story paragraph");
    };
    assert_eq!(
        p.inlines
            .iter()
            .filter_map(|i| match i {
                Inline::NoteReference { index, .. } => Some(*index),
                _ => None,
            })
            .collect::<Vec<_>>(),
        [0, 1]
    );
    for (note, text) in d.footnotes.iter().zip(["Vestibulum", "Proin"]) {
        assert!(texts(&note.blocks).join(" ").starts_with(text));
        assert!(note.blocks.iter().all(|b|matches!(b,Block::Paragraph(p) if !p.inlines.iter().any(|i|matches!(i,Inline::NoteReference{..})))));
    }
}

#[test]
fn revised_symbols_and_tables_inside_notes_reopen_as_rtf() {
    use compose::{Cell, Note, NoteKind, Paragraph, Revision, RevisionKind, Row, RunProps, Table};
    let cell = Cell {
        blocks: vec![Block::Paragraph(Paragraph {
            inlines: vec![Inline::Text {
                text: "Cell in note".into(),
                props: Default::default(),
            }],
            ..Default::default()
        })],
        ..Default::default()
    };
    let document = Document {
        body: vec![Block::Paragraph(Paragraph {
            inlines: vec![
                Inline::Symbol {
                    font: "Symbol".into(),
                    character: 0xf0a5,
                    props: RunProps {
                        revision: Some(Revision {
                            kind: RevisionKind::Inserted,
                            author: "Ada".into(),
                            date: None,
                        }),
                        ..Default::default()
                    },
                },
                Inline::NoteReference {
                    kind: NoteKind::Footnote,
                    index: 0,
                    props: Default::default(),
                },
            ],
            ..Default::default()
        })],
        footnotes: vec![Note {
            blocks: vec![Block::Table(Table {
                grid: vec![1440],
                rows: vec![Row {
                    cells: vec![cell],
                    ..Default::default()
                }],
                ..Default::default()
            })],
        }],
        ..Default::default()
    };
    let input = compose::write(&document)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let output = convert(&input, F::Rtf, &Options::new()).unwrap();
    let reopened = litchi_rtf::Package::from_bytes(&output.output).unwrap();
    assert!(
        reopened
            .fields()
            .iter()
            .any(|f| f.instruction.starts_with("SYMBOL"))
    );
    assert!(reopened.notes()[0].content.contains("Cell in note"));
    assert!(output.report.findings_in(Category::TrackedChanges).count() > 0);
    assert!(output.report.findings_in(Category::Tables).count() > 0);
}

#[test]
fn relative_font_sizes_follow_the_chain_and_refuse_an_unknown_base() {
    let flat = |styles: &str, para: &str| {
        format!(
            r#"{PREFIX}<o:styles>{styles}</o:styles><o:body><o:text><t:p t:style-name="{para}">Size</t:p></o:text></o:body></o:document>"#
        )
    };
    let named = r#"<s:style s:name="Largest" s:family="paragraph" s:parent-style-name="Larger"><s:text-properties f:font-size="200%"/></s:style><s:style s:name="Larger" s:family="paragraph" s:parent-style-name="Base"><s:text-properties f:font-size="150%"/></s:style><s:style s:name="Base" s:family="paragraph"><s:text-properties f:font-size="10pt"/></s:style>"#;
    let strict = Options::new().on_loss(OnLoss::Fail);
    let largest = flat(named, "Largest");
    assert!(
        matches!(convert(largest.as_bytes(),F::Docx,&strict),Err(Error::LossRefused{finding}) if finding.reason == litchi_convert::Reason::UnverifiedRendering)
    );
    let out = convert(largest.as_bytes(), F::Docx, &Options::new()).unwrap();
    let d = reopen(&out.output);
    let size = |name: &str| d.styles.iter().find(|v| v.name == name).unwrap().run.size;
    assert_eq!(size("Larger"), Some(30));
    assert_eq!(size("Largest"), Some(60));
    let missing = r#"<s:style s:name="Unbased" s:family="paragraph"><s:text-properties f:font-size="130%"/></s:style>"#;
    assert!(
        matches!(convert(flat(missing,"Unbased").as_bytes(),F::Docx,&strict),Err(Error::LossRefused{finding}) if finding.category==Category::CharacterFormatting)
    );
}

#[test]
fn unrepresentable_paragraph_measures_are_reported() {
    let flat = |attr: &str| {
        format!(
            r#"{PREFIX}<o:styles><s:style s:name="Body" s:family="paragraph"><s:paragraph-properties {attr}/></s:style></o:styles><o:body><o:text><t:p t:style-name="Body">Spacing</t:p></o:text></o:body></o:document>"#
        )
    };
    let relative = flat(r#"f:margin-left="5%""#);
    assert!(
        matches!(convert(relative.as_bytes(),F::Docx,&Options::new().on_loss(OnLoss::Fail)),Err(Error::LossRefused{finding}) if finding.category==Category::ParagraphFormatting)
    );
    let spacing = convert(
        flat(r#"f:line-height="150.5%""#).as_bytes(),
        F::Docx,
        &Options::new(),
    )
    .unwrap();
    assert!(
        spacing
            .report
            .findings_in(Category::ParagraphFormatting)
            .any(|f| f.reason == litchi_convert::Reason::Rounded)
    );
    let d = reopen(&spacing.output);
    assert_eq!(
        d.styles
            .iter()
            .find(|v| v.name == "Body")
            .unwrap()
            .paragraph
            .line_spacing,
        Some(compose::LineSpacing::Auto(361))
    );
}

#[test]
fn bookmark_references_preserve_refresh_semantics() {
    for name in ["bookmark-ref", "reference-ref"] {
        for (attr, instruction) in [
            ("", "PAGEREF"),
            ("page", "PAGEREF"),
            ("text", "REF"),
            ("direction", "REF"),
        ] {
            let attribute = if attr.is_empty() {
                String::new()
            } else {
                format!(r#" t:reference-format="{attr}""#)
            };
            let xml = format!(
                r#"{PREFIX}<o:body><o:text><t:p><t:bookmark t:name="Item"/><t:{name} t:ref-name="Item"{attribute}>1</t:{name}></t:p></o:text></o:body></o:document>"#
            );
            // The instruction survives, but refreshing an unresolved or
            // empty mark can replace the cached label on first display.
            let converted = convert(xml.as_bytes(), F::Docx, &Options::new()).unwrap();
            assert!(
                converted
                    .report
                    .findings_in(Category::Fields)
                    .next()
                    .is_some()
            );
            assert!(matches!(
                convert(
                    xml.as_bytes(),
                    F::Docx,
                    &Options::new().on_loss(OnLoss::Fail)
                ),
                Err(Error::LossRefused { .. })
            ));
            let Block::Paragraph(p) = &reopen(&converted.output).body[0] else {
                panic!()
            };
            assert!(p.inlines.iter().any(|v| matches!(v, Inline::FieldCode{code,..} if code.starts_with(instruction) && code.contains("Item") && (attr!="direction" || code.contains(r"\p")))));
        }
    }
    let xml = format!(
        r#"{PREFIX}<o:body><o:text><t:p><t:reference-ref t:ref-name="Item" t:reference-format="chapter">3</t:reference-ref></t:p></o:text></o:body></o:document>"#
    );
    let converted = convert(xml.as_bytes(), F::Docx, &Options::new()).unwrap();
    assert!(
        converted
            .report
            .findings_in(Category::Fields)
            .next()
            .is_some()
    );
    assert_eq!(texts(&reopen(&converted.output).body), ["3"]);
}

#[test]
fn large_word_tables_publish_and_reopen() {
    let dir = tempfile::tempdir().unwrap();
    let flat = format!(
        r#"{PREFIX}<o:body><o:text><c:table><c:table-row c:number-rows-repeated="5000"><c:table-cell c:number-columns-repeated="20"><t:p>x</t:p></c:table-cell></c:table-row></c:table></o:text></o:body></o:document>"#
    );
    let mut row = String::from(r"\trowd");
    for col in 1..=20 {
        row.push_str(&format!(r"\cellx{}", col * 200));
    }
    row.push_str(r"\intbl ");
    row.push_str(&r"x\cell ".repeat(20));
    row.push_str(r"\row ");
    let rtf = format!(r"{{\rtf1\ansi {}}}", row.repeat(5000));
    let mut errors = Vec::new();
    let odt = litchi_odt::flat::Document::from_bytes(flat.as_bytes())
        .unwrap()
        .to_package()
        .unwrap();
    for (name, source) in [
        ("ledger.odt", odt.as_bytes()),
        ("ledger.rtf", rtf.as_bytes()),
    ] {
        let input = dir.path().join(name);
        std::fs::write(&input, source).unwrap();
        for ext in ["docx", "doc"] {
            let path = dir.path().join(format!("{name}.{ext}"));
            if let Err(e) = convert_file(&input, &path, &Options::new()) {
                errors.push(format!("{name} -> {ext}: {e:?}"));
                continue;
            }
            let bytes = std::fs::read(path).unwrap();
            let text = if ext == "doc" {
                litchi_doc::Package::from_bytes(&bytes)
                    .unwrap()
                    .document()
                    .text()
                    .unwrap()
            } else {
                let pkg = Package::from_bytes(&bytes).unwrap();
                let text = pkg
                    .document()
                    .unwrap()
                    .text_with_paragraph_separator("\n")
                    .unwrap();
                assert_eq!(text.matches('x').count(), 100_000);
                let d = compose::read(&pkg).unwrap().0;
                let table = d
                    .body
                    .iter()
                    .find_map(|b| match b {
                        Block::Table(t) => Some(t),
                        _ => None,
                    })
                    .unwrap();
                assert_eq!(table.rows.len(), 5000);
                assert!(table.rows.iter().all(|r| r.cells.len() == 20));
                texts(&d.body).join("")
            };
            assert_eq!(text.matches('x').count(), 100_000);
        }
    }
    assert!(errors.is_empty(), "{errors:#?}");
}

#[test]
fn table_cell_emphasis_is_preserved_or_reported() {
    let input = br"{\rtf1\ansi\trowd\cellx1440\pard\intbl {\b Bold} plain\cell\row\pard\par}";
    let output = convert(input, F::Docx, &Options::new()).unwrap();
    let d = reopen(&output.output);
    let Block::Table(t) = &d.body[0] else {
        panic!()
    };
    let Block::Paragraph(p) = &t.rows[0].cells[0].blocks[0] else {
        panic!()
    };
    let preserved=p.inlines.iter().any(|v| matches!(v,Inline::Text{text,props} if text=="Bold" && props.bold==Some(true)))
        && p.inlines.iter().any(|v| matches!(v,Inline::Text{text,props} if text.contains("plain") && props.bold!=Some(true)));
    if !preserved {
        assert!(
            output
                .report
                .findings_in(Category::CharacterFormatting)
                .next()
                .is_some()
        );
        assert!(matches!(
            convert(input, F::Docx, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn raster_pictures_without_goal_sizes_use_physical_resolution() {
    let png = "89504e470d0a1a0a0000000d49484452000000600000006008020000006dfae06f000000097048597300000ec400000ec401952b0e1b";
    let tail = "000000d449444154789cedd0c10dc02010c0b083fd776e274079c2c39e20ca9af986b37d3be0750605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a06050302818140c0a0605838241c1a060503028fc09be01bf58ed50cc0000000049454e44ae426082";
    for (header, declared) in [(png, true), (&png[..66], false)] {
        let input = format!(r"{{\rtf1\ansi {{\pict\pngblip\picw96\pich96 {header}{tail}}}}}");
        let out = convert(input.as_bytes(), F::Docx, &Options::new()).unwrap();
        let d = reopen(&out.output);
        let Block::Paragraph(p) = &d.body[0] else {
            panic!()
        };
        let pic = p
            .inlines
            .iter()
            .find_map(|v| {
                if let Inline::Picture(pic) = v {
                    Some(pic)
                } else {
                    None
                }
            })
            .unwrap();
        assert!((913700..=914400).contains(&pic.width) && pic.height == pic.width);
        assert_eq!(
            out.report.findings_in(Category::Images).any(|f| matches!(
                f.reason,
                litchi_convert::Reason::AssumedImageDpi { dpi: 96 }
            )),
            !declared
        );
    }
}

#[test]
fn odt_comment_dates_and_character_borders_use_valid_odf_values() {
    for (input, category) in [
        (
            include_bytes!(
                "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/fdo38244.rtf"
            )
            .as_slice(),
            Category::Comments,
        ),
        (
            include_bytes!("../../../test-data/ole/doc/FloatingPictures.doc").as_slice(),
            Category::CharacterFormatting,
        ),
    ] {
        let output = convert(input, F::Odt, &Options::new()).unwrap();
        let doc = litchi_odt::Package::from_bytes(&output.output)
            .unwrap()
            .document()
            .unwrap();
        for part in ["content.xml", "styles.xml"] {
            let bytes = doc.member_data(part).unwrap().unwrap();
            let xml = roxmltree::Document::parse(std::str::from_utf8(&bytes).unwrap()).unwrap();
            for n in xml.descendants().filter(roxmltree::Node::is_element) {
                if n.has_tag_name((litchi_odf_common::namespace::STYLENS, "text-properties")) {
                    assert!(
                        n.attribute((litchi_odf_common::namespace::FONS, "border"))
                            .is_none()
                    );
                }
                if n.has_tag_name((litchi_odf_common::namespace::DCNS, "date")) {
                    assert!(litchi_core::metadata::Timestamp::parse(n.text().unwrap()).is_ok());
                }
            }
        }
        assert!(output.report.findings_in(category).next().is_some());
    }
}

#[test]
fn flat_custom_properties_and_rtf_revision_have_fidelity_accounting() {
    let xml = format!(
        r#"{PREFIX}<o:meta xmlns:m="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"><m:user-defined m:name="Case">Orchard</m:user-defined></o:meta><o:body><o:text><t:p>Body</t:p></o:text></o:body></o:document>"#
    );
    assert!(matches!(
        convert(
            xml.as_bytes(),
            F::Docx,
            &Options::new().on_loss(OnLoss::Fail)
        ),
        Err(Error::LossRefused { .. })
    ));
    let mut model = reopen(&convert_as(xml.as_bytes(), F::Docx));
    model.metadata.revision = Some("17".into());
    let input = compose::write(&model).unwrap().package.to_bytes().unwrap();
    let output = convert(&input, F::Rtf, &Options::new()).unwrap();
    assert_eq!(
        litchi_rtf::Package::from_bytes(&output.output)
            .unwrap()
            .info()
            .version,
        Some(17)
    );
}

#[test]
fn odt_author_fields_distinguish_current_user_from_creator() {
    let xml = format!(
        "{PREFIX}<o:body><o:text><t:p><t:author-name>Taylor</t:author-name><t:initial-creator>Ada</t:initial-creator><t:creator>Kim</t:creator></t:p></o:text></o:body></o:document>"
    );
    let doc = reopen(&convert_as(xml.as_bytes(), F::Docx));
    let Block::Paragraph(p) = &doc.body[0] else {
        panic!()
    };
    let instructions: Vec<_> = p
        .inlines
        .iter()
        .filter_map(|i| match i {
            Inline::FieldCode { code, .. } => Some(code.as_str()),
            _ => None,
        })
        .collect();
    assert_eq!(instructions, ["USERNAME", "AUTHOR", "LASTSAVEDBY"]);
}

#[test]
fn odt_unsupported_case_transforms_report_character_formatting() {
    for (transform, loss) in [
        ("lowercase", true),
        ("capitalize", true),
        ("uppercase", false),
        ("none", false),
    ] {
        let xml = format!(
            r#"{PREFIX}<o:automatic-styles><s:style s:name="Case" s:family="text"><s:text-properties f:text-transform="{transform}"/></s:style></o:automatic-styles><o:body><o:text><t:p><t:span t:style-name="Case">Apples</t:span></t:p></o:text></o:body></o:document>"#
        );
        let out = convert(xml.as_bytes(), F::Docx, &Options::new()).unwrap();
        assert_eq!(
            out.report
                .findings_in(Category::CharacterFormatting)
                .any(|f| f.reason != litchi_convert::Reason::UnverifiedRendering),
            loss
        );
        assert!(matches!(
            convert(
                xml.as_bytes(),
                F::Docx,
                &Options::new().on_loss(OnLoss::Fail)
            ),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn rtf_note_options_refuse_strict_loss() {
    let input = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/writerfilter/rtftok/data/endnote-at-section-end.rtf"
    );
    for target in [F::Docx, F::Doc] {
        let output = convert(input, target, &Options::new()).unwrap();
        assert!(
            output
                .report
                .findings_in(Category::FootnotesEndnotes)
                .next()
                .is_some()
        );
        assert!(matches!(
            convert(input, target, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn rtf_picture_crop_is_reported_before_publication() {
    let input=br"{\rtf1\ansi {\pict\pngblip\picw1\pich1\picwgoal1440\pichgoal1440\piccropl360 89504e470d0a1a0a0000000d4948445200000001000000010802000000907753de0000000c49444154789c63606060000000040001f61738550000000049454e44ae426082}}";
    for target in [F::Docx, F::Doc] {
        let out = convert(input, target, &Options::new()).unwrap();
        assert!(out.report.findings_in(Category::Images).next().is_some());
        assert!(matches!(
            convert(input, target, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn odt_review_dates_normalize_offsets_and_report_minute_precision() {
    for (date, loss) in [
        ("2020-05-17T01:45:00+02:00", false),
        ("2020-05-17T01:45:53+02:00", true),
    ] {
        let info = format!("<dc:creator>Ada</dc:creator><dc:date>{date}</dc:date>");
        let xml = format!(
            r#"{PREFIX}<o:body><o:text><t:tracked-changes><t:changed-region t:id="r"><t:insertion><o:change-info>{info}</o:change-info></t:insertion></t:changed-region></t:tracked-changes><t:p><t:change-start t:change-id="r"/>New<t:change-end t:change-id="r"/><o:annotation>{info}<t:p>Hi</t:p></o:annotation></t:p></o:text></o:body></o:document>"#
        );
        let out = convert(xml.as_bytes(), F::Docx, &Options::new()).unwrap();
        let doc = reopen(&out.output);
        let Block::Paragraph(p) = &doc.body[0] else {
            panic!()
        };
        let rev = p
            .inlines
            .iter()
            .find_map(|i| match i {
                Inline::Text { props, .. } => props.revision.as_ref(),
                _ => None,
            })
            .unwrap();
        for (category, stamp) in [
            (Category::Comments, doc.comments[0].date),
            (Category::TrackedChanges, rev.date),
        ] {
            let d = stamp.unwrap();
            assert_eq!(
                (d.year, d.month, d.day, d.hour, d.minute),
                (2020, 5, 16, 23, 45)
            );
            assert_eq!(
                out.report
                    .findings_in(category)
                    .any(|f| f.reason != litchi_convert::Reason::UnverifiedRendering),
                loss
            );
        }
    }
}

#[test]
fn odt_collapsed_space_keeps_the_originating_run() {
    let xml = format!(
        r#"{PREFIX}<o:automatic-styles><s:style s:name="Bold" s:family="text"><s:text-properties f:font-weight="bold"/></s:style></o:automatic-styles><o:body><o:text><t:p>Just <t:span t:style-name="Bold">  bold </t:span> plain </t:p></o:text></o:body></o:document>"#
    );
    let doc = reopen(&convert_as(xml.as_bytes(), F::Docx));
    let Block::Paragraph(p) = &doc.body[0] else {
        panic!()
    };
    let runs: Vec<_> = p
        .inlines
        .iter()
        .filter_map(|i| match i {
            Inline::Text { text, props } => Some((text.as_str(), props.bold == Some(true))),
            _ => None,
        })
        .collect();
    assert_eq!(runs, [("Just ", false), ("bold ", true), ("plain", false)]);
}

#[test]
fn rtf_cell_paragraph_alignment_survives_publication() {
    let input =
        br"{\rtf1\ansi\trowd\cellx1440\pard\intbl\qc Center\par\qr Right\cell\row\pard\par}";
    let doc = reopen(&convert_as(input, F::Docx));
    let Block::Table(t) = &doc.body[0] else {
        panic!()
    };
    let align: Vec<_> = t.rows[0].cells[0]
        .blocks
        .iter()
        .map(|b| match b {
            Block::Paragraph(p) => p.props.alignment,
            _ => panic!(),
        })
        .collect();
    assert_eq!(
        align,
        [
            Some(compose::Alignment::Center),
            Some(compose::Alignment::Right)
        ]
    );
    let plain = br"{\rtf1\ansi\trowd\cellx1440\pard\intbl Plain\cell\row}";
    let d = reopen(&convert_as(plain, F::Docx));
    let Block::Table(t) = &d.body[0] else {
        panic!()
    };
    let Block::Paragraph(p) = &t.rows[0].cells[0].blocks[0] else {
        panic!()
    };
    assert_eq!(p.props.alignment, None);
}

#[test]
fn rtf_mixed_story_character_spans_have_fidelity_findings() {
    for story in [
        r"{\header {\b Bold} plain}",
        r"{\footer {\b Bold} plain}",
        r"{\footnote {\b Bold} plain}",
    ] {
        let input = format!(r"{{\rtf1\ansi Body{story}}}");
        let out = convert(input.as_bytes(), F::Docx, &Options::new()).unwrap();
        assert!(
            out.report
                .findings_in(Category::CharacterFormatting)
                .next()
                .is_some(),
            "{story}"
        );
        assert!(matches!(
            convert(
                input.as_bytes(),
                F::Docx,
                &Options::new().on_loss(OnLoss::Fail)
            ),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn unrepresented_story_properties_are_visible_to_strict_conversion() {
    let textbox = format!(
        r#"{PREFIX}<o:automatic-styles><s:style s:name="B" s:family="text"><s:text-properties f:font-weight="bold"/></s:style></o:automatic-styles><o:body><o:text><t:p><d:frame t:anchor-type="as-char"><d:text-box><t:p><t:span t:style-name="B">Bold</t:span> plain</t:p></d:text-box></d:frame></t:p></o:text></o:body></o:document>"#
    );
    let language = format!(
        r#"{PREFIX}<o:automatic-styles><s:style s:name="L" s:family="text"><s:text-properties f:language="qaa" f:country="ZZ"/></s:style></o:automatic-styles><o:body><o:text><t:p><t:span t:style-name="L">Review</t:span></t:p></o:text></o:body></o:document>"#
    );
    let semibold = language.replace(
        r#"f:language="qaa" f:country="ZZ""#,
        r#"f:font-weight="600""#,
    );
    for (input, category) in [
        (textbox.as_bytes(), Category::CharacterFormatting),
        (semibold.as_bytes(), Category::CharacterFormatting),
        (language.as_bytes(), Category::CharacterFormatting),
        (
            br"{\rtf1\ansi {\field{\*\fldinst AUTHOR}{\fldrslt {\b Bold} plain}}}",
            Category::Fields,
        ),
        (
            br"{\rtf1\ansi Body{\footnote\pard\qr Right}}",
            Category::ParagraphFormatting,
        ),
        (
            br"{\rtf1\ansi\trowd\clpadl120\clpadfl3\cellx2000\pard\intbl Pad\cell\row}",
            Category::Tables,
        ),
    ] {
        let output = convert(input, F::Docx, &Options::new()).unwrap();
        assert!(
            output.report.findings_in(category).next().is_some(),
            "{category:?}"
        );
        assert!(matches!(
            convert(input, F::Docx, &Options::new().on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
    }
}

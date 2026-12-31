//! Current text and review history of conversions to binary Word.
#![cfg(feature = "word")]

use litchi_convert::{Category, FileFormat, Options, convert};
use litchi_doc::{Package, tracked_revision::RevisionKind};

const REVIEW: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-review-controls.docx");
const MOVES: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-tracked-moves.docx");

fn doc(input: &[u8]) -> Package {
    let output = convert(input, FileFormat::Doc, &Options::new()).unwrap();
    Package::from_bytes(&output.output).unwrap()
}

fn review(package: &Package, accept: bool) -> String {
    let mut edit = package.edit_tracked_revisions().unwrap();
    for _ in edit.revisions().unwrap() {
        if accept {
            edit.accept(0).unwrap();
        } else {
            edit.reject(0).unwrap();
        }
    }
    let commit = edit.commit().unwrap();
    let reopened = commit.package();
    assert!(reopened.tracked_revisions().unwrap().is_empty());
    reopened.document().text().unwrap()
}

#[test]
fn replacement_ends_before_the_unchanged_paragraph_mark() {
    let package = doc(REVIEW);
    let revisions = package.tracked_revisions().unwrap();
    assert_eq!(revisions.len(), 2);
    for (rev, kind) in revisions
        .iter()
        .zip([RevisionKind::Insertion, RevisionKind::Deletion])
    {
        assert_eq!(rev.kind, kind);
        assert_eq!(rev.author, "Ryker Zhu");
        let date = rev.timestamp.unwrap();
        assert_eq!(
            (date.year, date.month, date.day, date.hour, date.minute),
            (2026, 10, 15, 13, 49)
        );
        assert_eq!(rev.end_cp - rev.start_cp, 17);
    }
    let current = package.document().text().unwrap();
    assert!(current.contains("REVIEW_INSERT_003"));
    assert!(!current.contains("REVIEW_DELETE_003"));
    assert_eq!(review(&package, true), current);
    assert_eq!(
        review(&package, false),
        current.replace("REVIEW_INSERT_003", "REVIEW_DELETE_003")
    );
}

#[test]
fn moving_a_paragraph_tracks_its_boundary_at_both_ends() {
    let package = doc(MOVES);
    let original = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/word/word-tracked-moves.doc"
    ))
    .unwrap();
    for accept in [false, true] {
        assert_eq!(review(&package, accept), review(&original, accept));
    }
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_tracks_the_break_with_the_moved_paragraph() {
    let output = convert(MOVES, FileFormat::Rtf, &Options::new()).unwrap();
    let rtf = String::from_utf8(output.output).unwrap();
    let mut marks = rtf.split(r"\par}").filter_map(|s| s.rsplit_once('{'));
    for control in [r"\deleted", r"\revised"] {
        assert!(marks.next().unwrap().1.contains(control));
    }
}

#[test]
fn deleted_word_and_cell_do_not_become_ordinary_text() {
    let input = include_bytes!("../../../test-data/officecli/examples/word/revisions.docx");
    let output = convert(input, FileFormat::Doc, &Options::new()).unwrap();
    let package = Package::from_bytes(&output.output).unwrap();
    let text = package.document().text().unwrap();
    for removed in [
        "OBSOLETE",
        "tracked-deleted",
        "being relocated",
        "row3 a",
        "as a DELETION",
    ] {
        assert!(!text.contains(removed), "{removed}: {text}");
    }
    for kept in [
        "row3 b",
        "row3 c",
        "The cat jumped",
        "Replace BAZ",
        "Destination:",
    ] {
        assert!(text.contains(kept), "{kept}: {text}");
    }
    assert!(
        output
            .report
            .findings_in(Category::TrackedChanges)
            .next()
            .is_some()
    );
}

#[test]
fn changes_in_other_stories_settle_before_binary_publication() {
    use litchi_docx::compose::{
        Block, Comment, Document, HeaderFooterSet, Inline, Note, NoteKind, Paragraph, Revision,
        RevisionKind, RunProps, Section, write,
    };
    let change = |kind| RunProps {
        revision: Some(Revision {
            kind,
            author: "Ada".into(),
            date: None,
        }),
        ..Default::default()
    };
    let story = |label: &str| {
        vec![Block::Paragraph(Paragraph {
            inlines: vec![
                Inline::Text {
                    text: format!("old{label}"),
                    props: change(RevisionKind::Deleted),
                },
                Inline::Text {
                    text: format!("new{label}"),
                    props: change(RevisionKind::Inserted),
                },
            ],
            ..Default::default()
        })]
    };
    let source = Document {
        body: vec![Block::Paragraph(Paragraph {
            inlines: vec![
                Inline::Text {
                    text: "body".into(),
                    props: Default::default(),
                },
                Inline::NoteReference {
                    kind: NoteKind::Footnote,
                    index: 0,
                    props: Default::default(),
                },
                Inline::NoteReference {
                    kind: NoteKind::Endnote,
                    index: 0,
                    props: Default::default(),
                },
                Inline::CommentReference {
                    index: 0,
                    props: Default::default(),
                },
            ],
            ..Default::default()
        })],
        sections: vec![Section {
            end: 1,
            props: Default::default(),
            headers: HeaderFooterSet {
                default: Some(story("header")),
                ..Default::default()
            },
            footers: HeaderFooterSet {
                default: Some(story("footer")),
                ..Default::default()
            },
        }],
        comments: vec![Comment {
            author: "Ada".into(),
            blocks: story("comment"),
            ..Default::default()
        }],
        footnotes: vec![Note {
            blocks: story("footnote"),
        }],
        endnotes: vec![Note {
            blocks: story("endnote"),
        }],
        ..Default::default()
    };
    let bytes = write(&source).unwrap().package.to_bytes().unwrap();
    #[cfg(feature = "rtf")]
    {
        let rtf = convert(&bytes, FileFormat::Rtf, &Options::new()).unwrap();
        let text = String::from_utf8_lossy(&rtf.output);
        assert!(text.contains("newcomment") && !text.contains("oldcomment"));
    }
    let output = convert(&bytes, FileFormat::Doc, &Options::new()).unwrap();
    assert_eq!(
        output.report.findings_in(Category::TrackedChanges).count(),
        1
    );
    let package = Package::from_bytes(&output.output).unwrap();
    let text = package.document().text().unwrap();
    for label in ["header", "footer", "footnote", "endnote", "comment"] {
        assert!(!text.contains(&format!("old{label}")), "{text}");
        assert!(text.contains(&format!("new{label}")), "{text}");
    }
}

#[cfg(all(feature = "odt", feature = "rtf"))]
#[test]
fn rtf_and_odt_deletions_are_also_native_in_doc() {
    for target in [FileFormat::Rtf, FileFormat::Odt] {
        let other = convert(REVIEW, target, &Options::new()).unwrap();
        let package = doc(&other.output);
        let visible = package.document().text().unwrap();
        assert!(visible.contains("REVIEW_INSERT_003"));
        assert!(!visible.contains("REVIEW_DELETE_003"));
        assert!(review(&package, false).contains("REVIEW_DELETE_003"));
    }
}

#[test]
fn removed_structures_are_not_flattened_into_the_story() {
    let mut source = litchi_opc::OpcPackage::from_bytes(REVIEW, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/word/document.xml").unwrap();
    let xml = String::from_utf8(source.get_part(&uri).unwrap().blob().to_vec()).unwrap();
    let (before, _) = xml.split_once("<w:body>").unwrap();
    let body = r#"
      <w:p>
        <w:r><w:t>Public</w:t></w:r>
        <w:del w:id="1" w:author="A">
          <w:ins w:id="2" w:author="B"><w:r><w:t>secret nested</w:t></w:r></w:ins>
          <w:fldSimple w:instr=" AUTHOR "><w:r><w:delText>secret author</w:delText></w:r></w:fldSimple>
          <m:oMath><m:r><m:t>secret</m:t></m:r></m:oMath>
        </w:del>
      </w:p>
      <w:tbl>
        <w:tr><w:trPr><w:del w:id="3" w:author="A"/></w:trPr><w:tc><w:p><w:r><w:t>secret row</w:t></w:r></w:p></w:tc></w:tr>
        <w:tr><w:tc><w:p><w:r><w:t>Visible</w:t></w:r></w:p></w:tc></w:tr>
      </w:tbl>
      <w:p><w:r><w:drawing><wp:anchor><w:txbxContent><w:p>
        <w:moveFrom w:id="4" w:author="A"><w:r><w:t>secret box</w:t></w:r></w:moveFrom>
        <w:r><w:t>Caption</w:t></w:r>
      </w:p></w:txbxContent></wp:anchor></w:drawing></w:r></w:p>"#;
    let modified = format!("{before}<w:body>{body}</w:body></w:document>");
    source
        .replace_part_payloads(vec![(uri, modified.into_bytes())])
        .unwrap();
    let mut bytes = Vec::new();
    source.write_to(&mut bytes).unwrap();
    #[cfg(feature = "rtf")]
    {
        let rtf = convert(&bytes, FileFormat::Rtf, &Options::new()).unwrap();
        let text = litchi_rtf::Package::from_bytes(&rtf.output).unwrap();
        assert!(!text.text().contains("secret"));
    }
    let package = doc(&bytes);
    let text = package.document().text().unwrap();
    assert!(!text.contains("secret"), "{text}");
    for word in ["Public", "Visible", "Caption"] {
        assert!(text.contains(word), "{text}");
    }
}

#[cfg(feature = "rtf")]
#[test]
fn deleted_comment_references_also_remove_their_rtf_ranges() {
    use litchi_docx::compose::{
        Block, Comment, Document, Inline, Paragraph, Revision, RevisionKind, RunProps, write,
    };

    let deleted = RunProps {
        revision: Some(Revision {
            author: "Ada".into(),
            kind: RevisionKind::Deleted,
            date: None,
        }),
        ..Default::default()
    };
    for remove_text in [true, false] {
        let paragraph = |inlines| {
            Block::Paragraph(Paragraph {
                inlines,
                ..Default::default()
            })
        };
        let content = |text: &str| Inline::Text {
            text: text.into(),
            props: RunProps::default(),
        };
        let source = Document {
            body: vec![
                paragraph(vec![
                    Inline::CommentStart { index: 0 },
                    Inline::Text {
                        text: "Selected".into(),
                        props: if remove_text {
                            deleted.clone()
                        } else {
                            RunProps::default()
                        },
                    },
                    Inline::CommentEnd { index: 0 },
                    Inline::CommentReference {
                        index: 0,
                        props: deleted.clone(),
                    },
                ]),
                paragraph(vec![
                    Inline::CommentStart { index: 1 },
                    content("Neighbor"),
                    Inline::CommentEnd { index: 1 },
                    Inline::CommentReference {
                        index: 1,
                        props: RunProps::default(),
                    },
                ]),
            ],
            comments: ["Removed", "Survives"]
                .map(|text| Comment {
                    author: "Alice".into(),
                    blocks: vec![paragraph(vec![content(text)])],
                    ..Default::default()
                })
                .into(),
            ..Default::default()
        };
        let input = write(&source).unwrap().package.to_bytes().unwrap();
        let out = convert(&input, FileFormat::Rtf, &Options::new()).unwrap();
        let text = String::from_utf8_lossy(&out.output);
        assert!(!text.contains("Removed"));
        assert!(text.contains("Survives"));
        for tag in ["atrfstart", "atrfend", "atnref"] {
            assert_eq!(text.matches(tag).count(), 1, "{text}");
        }
        let doc = litchi_rtf::Package::from_bytes(&out.output).unwrap();
        assert_eq!(doc.text().contains("Selected"), !remove_text);
        assert!(doc.text().contains("Neighbor"));
    }
}

#[cfg(feature = "rtf")]
#[test]
fn commented_redlines_from_both_word_formats_reopen_as_rtf() {
    for input in [
        include_bytes!("../../../test-data/libreoffice-core/sw/qa/writerfilter/dmapper/data/redline-range-comment.docx").as_slice(),
        include_bytes!("../../../test-data/libreoffice-core/sw/qa/core/doc/data/bookmark-delete-redline.doc").as_slice(),
    ] {
        let out = convert(input, FileFormat::Rtf, &Options::new()).unwrap();
        litchi_rtf::Package::from_bytes(&out.output).unwrap();
        assert!(out.report.findings_in(Category::TrackedChanges).next().is_some());
    }
}

#[test]
fn excess_text_changes_are_settled_before_writing_doc() {
    use std::fmt::Write;
    let mut xml = String::from(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>"#,
    );
    for n in 0..32_769 {
        write!(xml, r#"<w:del w:id="{}" w:author="A"><w:r><w:delText>X</w:delText></w:r></w:del><w:ins w:id="{}" w:author="B"><w:r><w:t>Y</w:t></w:r></w:ins>"#, n*2, n*2+1).unwrap();
    }
    xml.push_str("</w:p></w:body></w:document>");
    let input = with_body_xml(xml);
    let out = convert(&input, FileFormat::Doc, &Options::new()).unwrap();
    let package = Package::from_bytes(&out.output).unwrap();
    assert_eq!(package.tracked_revisions().unwrap().len(), 65_536);
    let text = package.document().text().unwrap();
    assert_eq!(text.trim(), "Y".repeat(32_769));
    assert_eq!(out.report.findings_in(Category::TrackedChanges).count(), 1);
}

fn with_body_xml(xml: String) -> Vec<u8> {
    let mut source = litchi_opc::OpcPackage::from_bytes(REVIEW, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/word/document.xml").unwrap();
    source
        .replace_part_payloads(vec![(uri, xml.into_bytes())])
        .unwrap();
    let mut bytes = Vec::new();
    source.write_to(&mut bytes).unwrap();
    bytes
}

#[test]
fn overlapping_edits_disappear_on_both_word_decisions() {
    let insertion = r#"<w:ins w:id="1" w:author="Ada"/>"#;
    let deletion = r#"<w:del w:id="2" w:author="Bob"/>"#;
    for mark in [
        format!("{insertion}{deletion}"),
        format!("{deletion}{insertion}"),
    ] {
        let input = with_body_xml(format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:body><w:p><w:pPr><w:jc w:val="center"/><w:rPr>{mark}</w:rPr></w:pPr><w:r><w:t>First</w:t></w:r>
            <w:ins w:id="3" w:author="Ada"><w:del w:id="4" w:author="Bob"><w:r><w:delText>Removed</w:delText></w:r></w:del></w:ins>
            </w:p><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Second</w:t></w:r>
            <w:ins w:id="5" w:author="Cy"><w:r><w:t>Third</w:t></w:r></w:ins></w:p></w:body></w:document>"#
        ));
        let output = convert(&input, FileFormat::Doc, &Options::new()).unwrap();
        let package = Package::from_bytes(&output.output).unwrap();
        assert_eq!(review(&package, true).trim(), "FirstSecondThird");
        assert_eq!(review(&package, false).trim(), "FirstSecond");
        #[cfg(feature = "rtf")]
        {
            let output = convert(&input, FileFormat::Rtf, &Options::new()).unwrap();
            let file = litchi_rtf::Package::from_bytes(&output.output).unwrap();
            assert_eq!(
                file.raw()
                    .iter_paragraphs()
                    .next()
                    .unwrap()
                    .properties
                    .alignment,
                litchi_rtf::Alignment::Right
            );
        }
        assert!(
            output
                .report
                .findings_in(Category::TrackedChanges)
                .next()
                .is_some()
        );
    }
}

#[cfg(feature = "rtf")]
#[test]
fn word_rtf_author_zero_is_reserved_for_unknown() {
    let input = with_body_xml(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>
        <w:ins w:id="1" w:author="Ada"><w:r><w:t>A</w:t></w:r></w:ins>
        <w:del w:id="2" w:author="Bob"><w:r><w:delText>B</w:delText></w:r></w:del>
        <w:ins w:id="3" w:author="Cy"><w:r><w:t>C</w:t></w:r></w:ins>
        </w:p></w:body></w:document>"#.into());
    let rtf = convert(&input, FileFormat::Rtf, &Options::new()).unwrap();
    let text = String::from_utf8_lossy(&rtf.output);
    assert!(
        text.contains(r"\revtbl{Unknown;}{Ada;}{Bob;}{Cy;}"),
        "{text}"
    );
    let doc = litchi_rtf::Package::from_bytes(&rtf.output).unwrap();
    let names: Vec<_> = doc
        .revisions()
        .iter()
        .map(|r| (r.id, r.author.as_ref()))
        .collect();
    assert_eq!(names, [(1, "Ada"), (2, "Bob"), (3, "Cy")]);
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_deletions_keep_their_story_in_docx() {
    let input = concat!(
        r"{\rtf1\ansi{\*\revtbl{Unknown;}{Ada;}}",
        r"{\header A{\deleted OldHeader}B}{\footer C{\deleted OldFooter}D}",
        r"Body{\footnote X{\deleted OldNote}Y}{\footnote\ftnalt E{\deleted OldEnd}F}",
        r"{\*\atnid AM}{\*\atnauthor Ada}\chatn{\*\annotation C{\deleted OldComment}Z}",
        r#"{\field{\*\fldinst HYPERLINK "https://example.org"}{\fldrslt A{\deleted\revauthdel1 OldLink}B}}"#,
        r"{\field{\*\fldinst QUOTE value}{\fldrslt X{\deleted OldField}Y}}}",
    );
    let out = convert(input.as_bytes(), FileFormat::Docx, &Options::new()).unwrap();
    let zip = litchi_opc::OpcPackage::from_bytes(&out.output, Default::default()).unwrap();
    for (part, old) in [
        ("header1", "OldHeader"),
        ("footer1", "OldFooter"),
        ("footnotes", "OldNote"),
        ("endnotes", "OldEnd"),
        ("comments", "OldComment"),
        ("document", "OldLink"),
        ("document", "OldField"),
    ] {
        let uri = litchi_opc::PackURI::new(format!("/word/{part}.xml")).unwrap();
        let xml = std::str::from_utf8(zip.get_part(&uri).unwrap().blob()).unwrap();
        assert!(
            xml.contains(&format!("<w:delText>{old}</w:delText>")),
            "{part}: {xml}"
        );
        assert_eq!(xml.matches(old).count(), 1);
    }
    let package = doc(input.as_bytes());
    let current = review(&package, true);
    let original = review(&package, false);
    assert!(!current.contains("Old"), "{current:?}");
    assert!(
        original.contains("OldLink") && original.contains("OldField"),
        "{original:?}"
    );
}

#[test]
fn settled_table_insertions_and_formatting_are_reported() {
    let input = with_body_xml(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:tbl><w:tr><w:trPr><w:ins w:id="1" w:author="Ada"/></w:trPr>
        <w:tc><w:tcPr><w:cellIns w:id="2" w:author="Bob"/></w:tcPr><w:p><w:r><w:rPr>
        <w:b/><w:rPrChange w:id="3" w:author="Cy"><w:rPr/></w:rPrChange>
        </w:rPr><w:t>Current</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>"#.into());
    let out = convert(&input, FileFormat::Doc, &Options::new()).unwrap();
    let count: u32 = out
        .report
        .findings_in(Category::TrackedChanges)
        .filter_map(|finding| match finding.reason {
            litchi_convert::Reason::FormattingProperty { count, .. } => Some(count),
            _ => None,
        })
        .sum();
    assert_eq!(count, 3);
    assert!(
        Package::from_bytes(&out.output)
            .unwrap()
            .document()
            .text()
            .unwrap()
            .contains("Current")
    );
}

#[cfg(feature = "odt")]
#[test]
fn odt_reports_a_lost_paragraph_revision() {
    let input = with_body_xml(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
        <w:p><w:pPr><w:rPr><w:del w:id="1" w:author="Ada"/></w:rPr></w:pPr><w:r><w:t>A</w:t></w:r></w:p>
        <w:p><w:r><w:t>B</w:t></w:r></w:p></w:body></w:document>"#.into());
    let out = convert(&input, FileFormat::Odt, &Options::new()).unwrap();
    assert!(out.report.findings_in(Category::TrackedChanges).any(|finding| matches!(finding.reason,litchi_convert::Reason::FormattingProperty{name,..} if name.contains("paragraph"))));
}

#[test]
fn fragmented_deletion_is_not_cut_off_at_a_run_boundary() {
    let count = litchi_doc::tracked_revision::MAX_REVISIONS + 1;
    let input = with_body_xml(format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body><w:p><w:del w:id="1" w:author="Ada">{}</w:del><w:r><w:t>Keep</w:t></w:r>
        </w:p></w:body></w:document>"#,
        "<w:r><w:delText>X</w:delText></w:r>".repeat(count)
    ));
    let package = doc(&input);
    let revisions = package.tracked_revisions().unwrap();
    assert_eq!(revisions.len(), 1);
    assert_eq!(revisions[0].end_cp as usize, count);
    assert_eq!(package.document().text().unwrap().trim(), "Keep");
}

#[test]
fn deleted_cell_paragraph_keeps_its_break_but_not_the_cell_terminator() {
    let input = with_body_xml(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body><w:tbl><w:tr><w:tc><w:p><w:pPr><w:rPr><w:del w:id="1" w:author="Ada"/></w:rPr></w:pPr>
        <w:del w:id="2" w:author="Ada"><w:r><w:delText>Old</w:delText></w:r></w:del></w:p>
        <w:p><w:r><w:t>Next</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:body></w:document>"#.into());
    let package = doc(&input);
    let marks = package.tracked_revisions().unwrap();
    assert_eq!(marks.len(), 1);
    let change = &marks[0];
    let range = litchi_doc::CpRange::new(change.start_cp, change.end_cp).unwrap();
    assert_eq!(package.document().text_in_range(range), "Old\r");
}

#[cfg(feature = "rtf")]
#[test]
fn rtf_cell_changes_stay_in_their_cell_on_rejection() {
    let input = br"{\rtf1\ansi FIRST\par BEFORE{\deleted\par}\trowd\cellx2300\cellx4600\pard\intbl K{\deleted OLD}{\revised NEW}eep\cell B\cell\row\pard AFTER\par}";
    let binary = doc(input);
    let current = review(&binary, true);
    assert!(current.contains("KNEWeep"), "{current:?}");
    assert!(!current.contains("OLD"));
    let original = review(&binary, false);
    assert!(original.starts_with("FIRST"), "{original:?}");
    assert!(original.contains("KOLDeep"), "{original:?}");
    let output = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let zip = litchi_opc::OpcPackage::from_bytes(&output.output, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/word/document.xml").unwrap();
    let xml = std::str::from_utf8(zip.get_part(&uri).unwrap().blob()).unwrap();
    let (body, table) = xml.split_once("<w:tbl>").unwrap();
    assert!(!body.contains("OLD") && !body.contains("NEW"));
    let cell = table.split_once("</w:tc>").unwrap().0;
    assert!(cell.contains("<w:delText>OLD</w:delText>"), "{cell}");
    assert!(cell.contains("<w:ins ") && cell.contains(">NEW<"), "{cell}");
}

#[cfg(feature = "rtf")]
#[test]
fn two_comments_in_one_paragraph_reach_rtf_through_doc() {
    let mut zip = litchi_opc::OpcPackage::from_bytes(REVIEW, Default::default()).unwrap();
    let document = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>
        <w:commentRangeStart w:id="0"/><w:r><w:t>One</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>
        <w:commentRangeStart w:id="1"/><w:r><w:t>Two</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>
        </w:p></w:body></w:document>"#;
    let comments = r#"<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:comment w:id="0" w:author="Ada"><w:p><w:r><w:t>A</w:t></w:r></w:p></w:comment>
        <w:comment w:id="1" w:author="Cy"><w:p><w:r><w:t>B</w:t></w:r></w:p></w:comment>
        </w:comments>"#;
    zip.replace_part_payloads(vec![
        (
            litchi_opc::PackURI::new("/word/document.xml").unwrap(),
            document.into(),
        ),
        (
            litchi_opc::PackURI::new("/word/comments.xml").unwrap(),
            comments.into(),
        ),
    ])
    .unwrap();
    let mut bytes = Vec::new();
    zip.write_to(&mut bytes).unwrap();
    let binary = convert(&bytes, FileFormat::Doc, &Options::new()).unwrap();
    let output = convert(&binary.output, FileFormat::Rtf, &Options::new()).unwrap();
    let file = litchi_rtf::Package::from_bytes(&output.output).unwrap();
    let mut anchors: Vec<_> = file
        .annotations()
        .iter()
        .map(|a| (a.position, a.range_end, a.text.as_ref()))
        .collect();
    anchors.sort_unstable();
    assert_eq!(anchors, [(0, 3, "A"), (3, 6, "B")]);
}

#[cfg(feature = "rtf")]
#[test]
fn a_deleted_note_reference_does_not_publish_a_live_note() {
    let input =
        br"{\rtf1\ansi\ftnbj\fet0 A{\deleted{\super\chftn}{\footnote\chftn GoneNote}}B\par}";
    let source = litchi_rtf::Package::from_bytes(input).unwrap();
    assert_eq!(source.to_bytes().unwrap(), input);
    let binary = doc(input);
    assert_eq!(binary.document().text().unwrap().trim(), "AB");
    let output = convert(input, FileFormat::Docx, &Options::new()).unwrap();
    let zip = litchi_opc::OpcPackage::from_bytes(&output.output, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/word/document.xml").unwrap();
    let xml = std::str::from_utf8(zip.get_part(&uri).unwrap().blob()).unwrap();
    assert!(
        !xml.contains("GoneNote") && !xml.contains("<w:footnoteReference"),
        "{xml}"
    );
}

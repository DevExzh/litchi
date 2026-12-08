//! Word stories and their structural counterparts in a reopened ODT.

#![cfg(feature = "odt")]

mod common;

use litchi_convert::{Category, Error, FileFormat, Limits, OnLoss, Options, Reason, convert};
use litchi_docx::compose::{self, Block, Document, Inline, Paragraph, RunProps};
use litchi_odt::body::{Attribute, Kind, Parts};

fn paragraph(text: &str) -> Block {
    Block::Paragraph(Paragraph {
        inlines: vec![Inline::Text {
            text: text.into(),
            props: Default::default(),
        }],
        ..Default::default()
    })
}

fn docx(doc: &Document) -> Vec<u8> {
    compose::write(doc).unwrap().package.to_bytes().unwrap()
}

// Word and ODT plain-text accessors have different story coverage. Pin the
// observed exceptions separately from the structural and visible-story checks.
fn text_floor(stem: &str, doc: bool) -> (f64, &'static str) {
    match (stem, doc) {
        ("word-document-protection", true) => {
            (0.909, "ODT includes the comment author and timestamp")
        },
        ("word-document-protection", false) => (0.811, "DOCX main text excludes comments"),
        ("word-layout-extensions", false) => (0.816, "DOCX main text excludes footnotes"),
        ("word-legacy-form", true) => (
            0.943,
            "DOC includes instructions for the three legacy form fields",
        ),
        ("word-mailmerge-fields", true) => (
            0.800,
            "DOC includes merge-field instructions alongside their caches",
        ),
        ("word-math-navigation", true) => (
            0.853,
            "DOC includes TOC, hyperlink and page-reference instructions",
        ),
        ("word-review-controls", true) => (
            0.826,
            "DOC includes revision and reference text, ODT includes annotation metadata",
        ),
        ("word-review-controls", false) => (
            0.744,
            "DOCX main text excludes both annotations and their metadata",
        ),
        ("word-tables-layout", true) => (
            0.947,
            "DOC includes the default header and footer and the PAGE instruction",
        ),
        ("word-text-structure", true) => (
            0.906,
            "DOC includes the hyperlink target, ODT includes annotation metadata",
        ),
        ("word-text-structure", false) => {
            (0.840, "DOCX main text excludes the note and annotation")
        },
        ("word-tracked-moves", _) => (
            0.860,
            "Word includes the moved-from paragraph, ODT stores it in a deletion",
        ),
        ("word-vector-diagram", true) => (
            0.741,
            "DOC includes SHAPE field code, ODT includes picture descriptions",
        ),
        ("word-vector-diagram", false) => {
            (0.711, "DOCX main text excludes the picture descriptions")
        },
        ("word-visual-objects", true) => (
            0.650,
            "DOC includes embedded-object instructions, ODT includes picture descriptions",
        ),
        ("word-visual-objects", false) => (
            0.676,
            "DOCX main text excludes image descriptions and joins text across frames",
        ),
        _ => (0.95, "ordinary main-story text"),
    }
}

#[test]
fn all_office_word_sources_keep_their_structural_features() {
    use std::ffi::OsStr;
    let dir = common::corpus_root().join("word");
    for entry in std::fs::read_dir(dir).unwrap() {
        let path = entry.unwrap().path();
        let ext = path.extension().and_then(OsStr::to_str);
        if !matches!(ext, Some("doc" | "docx")) {
            continue;
        }
        let stem = path.file_stem().unwrap().to_str().unwrap();
        let input = common::read(&path);
        let result = convert(&input, FileFormat::Odt, &Options::new());
        if stem.contains("encrypted") {
            assert!(
                matches!(result, Err(Error::PasswordRequired | Error::Read { .. })),
                "{stem}"
            );
            continue;
        }
        let converted = result.unwrap_or_else(|e| panic!("{stem} {ext:?}: {e:?}"));
        assert_eq!(
            converted.report.findings_in(Category::Text).count(),
            0,
            "per-story audit for {stem} {ext:?}"
        );
        if stem == "word-visual-objects" {
            assert!(converted.report.converted(Category::Images) >= 3);
        }
        if stem == "word-review-controls" {
            assert_eq!(converted.report.converted(Category::TrackedChanges), 2);
        }
        let bytes = converted.output;
        let doc = litchi_odt::Package::from_bytes(&bytes)
            .unwrap()
            .document()
            .unwrap();
        let binary = ext == Some("doc");
        let original = if binary {
            litchi_doc::Package::from_bytes(&input)
                .unwrap()
                .document()
                .text()
                .unwrap()
        } else {
            litchi_docx::Package::from_bytes(&input)
                .unwrap()
                .document()
                .unwrap()
                .text_with_paragraph_separator("\n")
                .unwrap()
        };
        let score = common::dice(&original, &doc.text().unwrap());
        let (floor, reason) = text_floor(stem, binary);
        assert!(
            score >= floor,
            "{stem} {ext:?}: {score:.5} < {floor}: {reason}"
        );
        let body = doc.body().unwrap();
        let count = |k| body.nodes().filter(|n| n.kind() == k).count();
        let levels: Vec<_> = body
            .nodes()
            .filter(|n| n.kind() == Kind::Heading)
            .map(|n| n.attribute(Attribute::OutlineLevel).unwrap().into_owned())
            .collect();
        let pages = doc.page_layouts().unwrap();
        let sections = if matches!(
            stem,
            "word-tables-layout" | "word-master-document" | "word-master-native"
        ) {
            2
        } else {
            1
        };
        assert_eq!(pages.len(), sections, "{stem}");
        assert_eq!(count(Kind::Section), sections, "{stem}");
        assert!(
            pages.iter().all(|p| p.properties.as_ref().is_some_and(|p| p
                .attributes()
                .iter()
                .any(|a| a.local_name() == "page-width"))),
            "{stem}"
        );
        assert!(!body.root().text().unwrap().trim().is_empty(), "{stem}");
        let expected = match stem {
            // Main-story lists, tables, notes, annotations and image placements.
            "word-text-structure" => (1, 0, 1, 0, 1, 0),
            "word-tables-layout" => (0, 2, 0, 1, 0, 0),
            "word-layout-extensions" => (0, 1, 1, 0, 0, 0),
            "word-mailmerge-source" => (0, 1, 0, 0, 0, 0),
            "word-review-controls" => (0, 0, 0, 0, 2, 0),
            "word-document-protection" => (0, 0, 0, 0, 1, 0),
            "word-visual-objects" => (0, 0, 0, 0, 0, if ext == Some("doc") { 4 } else { 3 }),
            "word-vector-diagram" => (0, 0, 0, 0, 0, if ext == Some("doc") { 2 } else { 1 }),
            "word-math-navigation" => (2, 0, 0, 0, 0, if ext == Some("doc") { 2 } else { 0 }),
            _ => (0, 0, 0, 0, 0, 0),
        };
        assert_eq!(
            (
                count(Kind::List),
                count(Kind::Table),
                doc.footnotes().unwrap().len(),
                doc.endnotes().unwrap().len(),
                doc.comments().unwrap().len(),
                doc.images().unwrap().len()
            ),
            expected,
            "{stem} {ext:?}"
        );
        if stem == "word-visual-objects" {
            assert!(body.nodes().any(|n| n.kind() == Kind::Frame
                && n.attribute(Attribute::AnchorType).as_deref() == Some("as-char")
                && n.attribute(Attribute::Width).is_some()));
            assert!(body.nodes().any(|n| n.kind() == Kind::Frame
                && n.attribute(Attribute::AnchorType).as_deref() == Some("paragraph")
                && n.attribute(Attribute::X).is_some()
                && n.attribute(Attribute::Width).as_deref() == Some("5.08cm")));
            assert_eq!(count(Kind::TextBox), 1);
            let manifest =
                litchi_odf_common::core::OwnedPackage::from_bytes(bytes.clone()).unwrap();
            for n in body.nodes().filter(|n| n.kind() == Kind::Image) {
                let path = n.attribute(Attribute::Href).unwrap();
                assert!(
                    path.starts_with("Pictures/") && !manifest.get_file(&path).unwrap().is_empty()
                );
            }
        }
        if matches!(stem, "word-review-controls" | "word-tracked-moves") {
            let revisions = doc.track_changes().unwrap();
            assert_eq!(revisions.len(), 2);
            assert!(
                revisions
                    .iter()
                    .all(|v| v.author.as_deref().is_some_and(|s| !s.is_empty()))
            );
        }
        if stem == "word-tables-layout" {
            assert!(
                body.nodes()
                    .any(|n| n.attribute(Attribute::ColumnsSpanned).as_deref() == Some("4"))
            );
            assert!(
                body.nodes()
                    .any(|n| n.attribute(Attribute::RowsSpanned).as_deref() == Some("2"))
            );
            assert!(count(Kind::CoveredCell) > 0);
            let fo = Some("urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0");
            assert_eq!(
                pages[0]
                    .properties
                    .as_ref()
                    .unwrap()
                    .attribute(fo, "page-width"),
                Some("21.59cm")
            );
            assert_eq!(
                pages[1]
                    .properties
                    .as_ref()
                    .unwrap()
                    .attribute(fo, "page-width"),
                Some("27.94cm")
            );
        }
        if stem == "word-text-structure" {
            assert_eq!(levels, ["1"]);
            assert_eq!(count(Kind::ListItem), 3);
            assert_eq!(doc.hyperlinks().unwrap().len(), 1);
            assert!(doc.footnotes().unwrap()[0].body().contains("footnote"));
            assert!(
                doc.comments().unwrap()[0]
                    .content
                    .contains("paragraph alpha")
            );
        }
        if stem == "word-math-navigation" {
            if ext == Some("docx") {
                let zip = litchi_odf_common::core::OwnedPackage::from_bytes(bytes.clone()).unwrap();
                let inline =
                    String::from_utf8(zip.get_file("Formula1/content.xml").unwrap()).unwrap();
                let display =
                    String::from_utf8(zip.get_file("Formula2/content.xml").unwrap()).unwrap();
                assert!(inline.contains("<math:mfrac>") && inline.contains("<math:msqrt>"));
                assert!(display.contains("<math:munderover>") && display.contains('∑'));
            }
            assert_eq!(levels, ["1", "1", "2"]);
            assert_eq!(
                Parts::build(body)
                    .unwrap()
                    .view(body)
                    .tables_of_contents()
                    .len(),
                1
            );
        }
    }
}

#[test]
fn repeated_character_properties_share_a_style_and_preserve_whitespace() {
    let props = RunProps {
        bold: Some(true),
        size: Some(21),
        ..Default::default()
    };
    let doc = Document {
        body: vec![Block::Paragraph(Paragraph {
            inlines: vec![
                Inline::Text {
                    text: "  before ".into(),
                    props: props.clone(),
                },
                Inline::Tab(Default::default()),
                Inline::Text {
                    text: " after  ".into(),
                    props,
                },
                Inline::SoftHyphen(Default::default()),
            ],
            ..Default::default()
        })],
        ..Default::default()
    };
    let result = convert(&docx(&doc), FileFormat::Odt, &Options::new()).unwrap();
    let odt = litchi_odt::Package::from_bytes(&result.output)
        .unwrap()
        .document()
        .unwrap();
    let body = odt.body().unwrap();
    let names: Vec<_> = body
        .nodes()
        .filter(|n| n.kind() == Kind::Span)
        .map(|n| n.style_name().unwrap().into_owned())
        .collect();
    assert_eq!(names.len(), 2);
    assert_eq!(names[0], names[1]);
    assert_eq!(body.root().text().unwrap(), "  before \t after  \u{ad}");
    assert_eq!(result.report.findings_in(Category::Text).count(), 0);
}

#[test]
fn unsupported_field_keeps_cache_and_obeys_loss_policy_with_verification_disabled() {
    let p = Paragraph {
        inlines: vec![
            Inline::FieldBegin(RunProps::default()),
            Inline::FieldCode {
                code: " MERGEFIELD Customer ".into(),
                props: RunProps::default(),
            },
            Inline::FieldSeparator(RunProps::default()),
            Inline::Text {
                text: "Ada & Co".into(),
                props: RunProps::default(),
            },
            Inline::FieldEnd(RunProps::default()),
        ],
        ..Default::default()
    };
    let bytes = docx(&Document {
        body: vec![Block::Paragraph(p)],
        ..Default::default()
    });
    for verify in [true, false] {
        let options = Options::new().verify_output(verify);
        let out = convert(&bytes, FileFormat::Odt, &options).unwrap();
        assert!(
            out.report
                .findings_in(Category::Fields)
                .any(|f| f.reason == Reason::CachedValueOnly)
        );
        assert_eq!(
            litchi_odt::Package::from_bytes(&out.output)
                .unwrap()
                .document()
                .unwrap()
                .body()
                .unwrap()
                .root()
                .text()
                .unwrap(),
            "Ada & Co"
        );
        assert!(matches!(
            convert(&bytes, FileFormat::Odt, &options.on_loss(OnLoss::Fail)),
            Err(Error::LossRefused { .. })
        ));
    }
}

#[test]
fn serialized_size_ceiling_holds_for_both_verification_settings() {
    let bytes = docx(&Document {
        body: vec![paragraph("hello")],
        ..Default::default()
    });
    let n = convert(&bytes, FileFormat::Odt, &Options::new())
        .unwrap()
        .output
        .len() as u64;
    for verify in [true, false] {
        for (limit, ok) in [(n, true), (n - 1, false)] {
            let result = convert(
                &bytes,
                FileFormat::Odt,
                &Options::new()
                    .verify_output(verify)
                    .limits(Limits::new().max_output_bytes(limit)),
            );
            if ok {
                assert_eq!(result.unwrap().output.len() as u64, n);
            } else {
                assert!(matches!(result, Err(Error::LimitExceeded { .. })));
            }
        }
    }
}

#[test]
fn page_masters_keep_all_six_regions_and_column_sections() {
    use compose::{Columns, HeaderFooterSet, Section, SectionProps, Settings};
    let set = |kind: &str| HeaderFooterSet {
        default: Some(vec![paragraph(&format!("regular {kind}"))]),
        first: Some(vec![paragraph(&format!("first {kind}"))]),
        even: Some(vec![paragraph(&format!("even {kind}"))]),
    };
    let doc = Document {
        body: vec![paragraph("first section"), paragraph("second section")],
        settings: Settings {
            even_and_odd_headers: true,
            ..Default::default()
        },
        sections: vec![
            Section {
                end: 1,
                props: SectionProps {
                    title_page: true,
                    ..Default::default()
                },
                headers: set("header"),
                footers: set("footer"),
            },
            Section {
                end: 2,
                props: SectionProps {
                    title_page: true,
                    landscape: true,
                    page_width: 15840,
                    page_height: 12240,
                    columns: Columns {
                        count: 2,
                        ..Default::default()
                    },
                    ..Default::default()
                },
                headers: Default::default(),
                footers: Default::default(),
            },
        ],
        ..Default::default()
    };
    let out = convert(&docx(&doc), FileFormat::Odt, &Options::new()).unwrap();
    let output = litchi_odt::Package::from_bytes(&out.output)
        .unwrap()
        .document()
        .unwrap();
    assert_eq!(output.sections().unwrap().len(), 2);
    assert_eq!(output.page_layouts().unwrap().len(), 2);
    let masters = output.master_pages().unwrap();
    assert_eq!(masters.len(), 2);
    use litchi_odf_common::style::master::Kind as Region;
    for master in masters {
        for (kind, text) in [
            (Region::Header, "regular header"),
            (Region::Footer, "regular footer"),
            (Region::HeaderFirst, "first header"),
            (Region::FooterFirst, "first footer"),
            (Region::HeaderLeft, "even header"),
            (Region::FooterLeft, "even footer"),
        ] {
            assert_eq!(master.region(kind).unwrap().text, text);
        }
    }
    assert_eq!(out.report.findings_in(Category::Text).count(), 0);
}

#[test]
fn nested_list_and_continuation_keep_the_instance_start_override() {
    use compose::{
        LevelAlignment, LevelSuffix, LevelText, ListDefinition, ListInstance, ListKind, ListLevel,
        NumberFormat, Numbering, NumberingRef,
    };
    let level = |n| ListLevel {
        start: 1,
        format: NumberFormat::DECIMAL,
        text: vec![LevelText::Level(n), LevelText::Literal(".".into())],
        alignment: LevelAlignment::Left,
        suffix: LevelSuffix::Tab,
        restart_after: None,
        legal: false,
        style: None,
        paragraph: Default::default(),
        run: Default::default(),
    };
    let item = |text, level| {
        let Block::Paragraph(mut p) = paragraph(text) else {
            unreachable!()
        };
        p.props.numbering = Some(NumberingRef {
            instance: Some(0),
            level,
        });
        Block::Paragraph(p)
    };
    let doc = Document {
        numbering: Numbering {
            definitions: vec![ListDefinition {
                id: 12,
                template: None,
                kind: ListKind::Multi,
                levels: vec![level(0), level(1)],
                name: None,
            }],
            instances: vec![ListInstance {
                definition: 0,
                start_overrides: vec![(0, 7)],
            }],
        },
        body: vec![
            item("seven", 0),
            item("nested", 1),
            paragraph("interruption"),
            item("eight", 0),
        ],
        ..Default::default()
    };
    let out = convert(&docx(&doc), FileFormat::Odt, &Options::new()).unwrap();
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
    let content = String::from_utf8(package.get_file("content.xml").unwrap()).unwrap();
    let styles = String::from_utf8(package.get_file("styles.xml").unwrap()).unwrap();
    assert!(styles.contains("text:start-value=\"7\""));
    assert!(content.contains("<text:list-item>"));
    assert!(content.contains("text:continue-list=\"list1\""));
    assert_eq!(content.matches("<text:list-item>").count(), 3);
}

#[test]
fn live_fields_keep_cached_results_and_bookmark_targets() {
    let mut p = Paragraph::default();
    p.inlines.push(Inline::BookmarkStart {
        id: 7,
        name: "target".into(),
    });
    p.inlines.push(Inline::Text {
        text: "marker".into(),
        props: Default::default(),
    });
    p.inlines.push(Inline::BookmarkEnd { id: 7 });
    for (code, value) in [
        ("PAGE", "2"),
        ("NUMPAGES", "10"),
        ("DATE", "May 8"),
        ("TIME", "10:30"),
        ("AUTHOR", "Ada"),
        ("TITLE", "Report"),
        ("REF target", "marker"),
        (r#"HYPERLINK \l "target""#, "link"),
    ] {
        p.inlines.extend([
            Inline::FieldBegin(Default::default()),
            Inline::FieldCode {
                code: code.into(),
                props: Default::default(),
            },
            Inline::FieldSeparator(Default::default()),
            Inline::Text {
                text: value.into(),
                props: Default::default(),
            },
            Inline::FieldEnd(Default::default()),
        ]);
    }
    let doc = Document {
        body: vec![Block::Paragraph(p)],
        ..Default::default()
    };
    let out = convert(&docx(&doc), FileFormat::Odt, &Options::new()).unwrap();
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
    let content = String::from_utf8(package.get_file("content.xml").unwrap()).unwrap();
    for (tag, value) in [
        ("page-number", "2"),
        ("page-count", "10"),
        ("date", "May 8"),
        ("time", "10:30"),
        ("author-name", "Ada"),
        ("title", "Report"),
        ("bookmark-ref", "marker"),
        ("a", "link"),
    ] {
        assert!(content.contains(&format!("<text:{tag}")));
        assert!(content.contains(&format!(">{value}</text:{tag}>")));
    }
    assert!(content.contains("xlink:href=\"#target\""));
    assert!(content.contains("text:ref-name=\"target\""));
}

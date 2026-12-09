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

/// The value of `name` on the start tag of an element's XML.
fn start_attribute<'a>(xml: &'a str, name: &str) -> Option<&'a str> {
    let tag = &xml[..xml.find('>')?];
    let at = tag.find(&format!(" {name}=\""))? + name.len() + 3;
    Some(&tag[at..at + tag[at..].find('"')?])
}

/// `n` in an ODF number format of the `1`, `a`, `A`, `i` and `I` kinds.
fn odf_number(format: &str, n: u32) -> String {
    let roman = |n: u32| {
        let mut n = n;
        let mut out = String::new();
        for (value, digits) in [
            (1000, "m"),
            (900, "cm"),
            (500, "d"),
            (400, "cd"),
            (100, "c"),
            (90, "xc"),
            (50, "l"),
            (40, "xl"),
            (10, "x"),
            (9, "ix"),
            (5, "v"),
            (4, "iv"),
            (1, "i"),
        ] {
            while n >= value {
                out.push_str(digits);
                n -= value;
            }
        }
        out
    };
    let alpha = |n: u32| {
        let letter = char::from(b'a' + u8::try_from((n - 1) % 26).unwrap());
        letter
            .to_string()
            .repeat(usize::try_from((n - 1) / 26 + 1).unwrap())
    };
    match format {
        "" => String::new(),
        "a" => alpha(n),
        "A" => alpha(n).to_uppercase(),
        "i" => roman(n),
        "I" => roman(n).to_uppercase(),
        _ => n.to_string(),
    }
}

/// The labels an ODF consumer shows on the body's top-level list items, in
/// document order: the counters of each list chain (`text:continue-list`)
/// and the prefix, displayed levels and suffix of the item's level style.
fn odt_body_list_labels(odt: &[u8]) -> Vec<String> {
    use litchi_odt::list_style::{Kind as LevelKind, parse};
    use std::collections::HashMap;
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(odt.to_vec()).unwrap();
    let part = |name| String::from_utf8(package.get_file(name).unwrap()).unwrap();
    let limits = litchi_odf_common::XmlStreamLimits::default();
    let mut styles = parse(&part("content.xml"), &limits).unwrap().styles;
    styles.extend(parse(&part("styles.xml"), &limits).unwrap().styles);
    let doc = litchi_odt::Package::from_bytes(odt)
        .unwrap()
        .document()
        .unwrap();
    let body = doc.body().unwrap();
    let mut chains: HashMap<String, Vec<Option<u32>>> = HashMap::new();
    let mut labels = Vec::new();
    for item in body.nodes().filter(|n| n.kind() == Kind::ListItem) {
        let mut lists = Vec::new();
        let mut outer = item.parent();
        let mut nested = false;
        while let Some(node) = outer {
            match node.kind() {
                Kind::List => lists.push(node),
                Kind::Cell | Kind::Frame | Kind::TextBox => nested = true,
                _ => {},
            }
            outer = node.parent();
        }
        let Some(&top) = lists.last() else { continue };
        if nested || item.xml().starts_with("<text:list-header") {
            continue;
        }
        let id = start_attribute(top.xml(), "xml:id").unwrap().to_owned();
        if !chains.contains_key(&id) {
            let counters = start_attribute(top.xml(), "text:continue-list")
                .and_then(|from| chains.get(from).cloned())
                .unwrap_or_else(|| vec![None; 10]);
            chains.insert(id.clone(), counters);
        }
        let style_name = start_attribute(top.xml(), "text:style-name").unwrap();
        let style = styles.iter().find(|s| s.name == style_name).unwrap();
        let depth = lists.len();
        let number_of = |level: usize| match style.level(u16::try_from(level).unwrap()) {
            Some(level) => match &level.kind {
                LevelKind::Number(number) => Some(number.clone()),
                _ => None,
            },
            None => None,
        };
        let counters = chains.get_mut(&id).unwrap();
        let label = match number_of(depth) {
            Some(number) => {
                let start: u32 = number
                    .start_value
                    .map_or(1, |v| v.as_str().parse().unwrap());
                let value = counters[depth].map_or(start, |v| v + 1);
                counters[depth] = Some(value);
                let shown: usize = number
                    .display_levels
                    .map_or(1, |v| v.as_str().parse().unwrap());
                let mut text = number.prefix.clone().unwrap_or_default();
                let numbers: Vec<String> = (depth + 1 - shown..=depth)
                    .map(|level| {
                        let format = number_of(level)
                            .and_then(|n| n.format)
                            .map(|f| f.as_str().to_owned())
                            .unwrap_or_default();
                        let value = counters[level].unwrap_or(1);
                        odf_number(&format, value)
                    })
                    .collect();
                text.push_str(&numbers.join("."));
                text.push_str(number.suffix.as_deref().unwrap_or_default());
                text
            },
            None => String::from("bullet"),
        };
        for deeper in &mut counters[depth + 1..] {
            *deeper = None;
        }
        labels.push(label);
    }
    labels
}

#[test]
fn doc_list_labels_come_from_level_references() {
    let path = common::corpus_root().join("word/word-math-navigation.doc");
    let input = common::read(&path);
    let source = litchi_doc::Package::from_bytes(&input).unwrap();
    let expected: Vec<String> = source
        .document()
        .elements_with_list_labels()
        .unwrap()
        .into_iter()
        .filter_map(|e| e.label)
        .map(|label| label.unwrap().text().to_owned())
        .collect();
    assert_eq!(expected, ["1.", "1.1.", "2."]);
    let output = convert(&input, FileFormat::Odt, &Options::new()).unwrap();
    assert_eq!(output.report.findings_in(Category::Numbering).count(), 0);
    assert_eq!(odt_body_list_labels(&output.output), expected);
}

#[test]
fn no_word_fixture_writes_a_percent_placeholder_into_a_list_label() {
    let dir = common::corpus_root().join("word");
    let mut seen = 0;
    for entry in std::fs::read_dir(dir).unwrap() {
        let path = entry.unwrap().path();
        let stem = path.file_stem().unwrap().to_string_lossy().into_owned();
        let ext = path.extension().and_then(std::ffi::OsStr::to_str);
        if !matches!(ext, Some("doc" | "docx")) || stem.contains("encrypted") {
            continue;
        }
        let out = convert(&common::read(&path), FileFormat::Odt, &Options::new()).unwrap();
        let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
        for part in ["styles.xml", "content.xml"] {
            let xml = String::from_utf8(package.get_file(part).unwrap()).unwrap();
            for attribute in ["style:num-prefix=\"", "style:num-suffix=\""] {
                for (at, _) in xml.match_indices(attribute) {
                    let value = &xml[at + attribute.len()..];
                    let value = &value[..value.find('"').unwrap()];
                    seen += 1;
                    assert!(
                        !value
                            .as_bytes()
                            .windows(2)
                            .any(|w| w[0] == b'%' && w[1].is_ascii_digit()),
                        "{stem}.{ext:?} {part}: {attribute}{value}"
                    );
                }
            }
        }
    }
    assert!(seen > 0);
}

#[test]
fn only_a_line_grid_snaps_lines_to_the_pitch() {
    use compose::{DocumentGrid, Section, SectionProps};
    for (grid, snaps, approximated) in [
        (DocumentGrid::None, false, false),
        (DocumentGrid::Lines, true, false),
        (DocumentGrid::LinesAndCharacters, true, true),
        (DocumentGrid::SnapToCharacters, false, true),
    ] {
        let doc = Document {
            body: vec![paragraph("grid")],
            sections: vec![Section {
                end: 1,
                props: SectionProps {
                    line_pitch: Some(360),
                    document_grid: grid,
                    ..Default::default()
                },
                headers: Default::default(),
                footers: Default::default(),
            }],
            ..Default::default()
        };
        let out = convert(&docx(&doc), FileFormat::Odt, &Options::new()).unwrap();
        let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
        let styles = String::from_utf8(package.get_file("styles.xml").unwrap()).unwrap();
        assert_eq!(
            styles.contains("style:layout-grid-mode=\"line\""),
            snaps,
            "{grid:?}"
        );
        assert_eq!(
            styles.contains("style:layout-grid-base-height=\"0.635cm\""),
            snaps,
            "{grid:?}"
        );
        assert_eq!(
            out.report.findings_in(Category::Sections).count() > 0,
            approximated,
            "{grid:?}"
        );
    }
    // Word's default `<w:docGrid w:linePitch="360"/>` has no grid.
    for stem in [
        "word-text-structure",
        "word-layout-extensions",
        "word-tables-layout",
    ] {
        let path = common::corpus_root().join(format!("word/{stem}.docx"));
        let out = convert(&common::read(&path), FileFormat::Odt, &Options::new()).unwrap();
        let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
        let styles = String::from_utf8(package.get_file("styles.xml").unwrap()).unwrap();
        assert!(!styles.contains("style:layout-grid-mode"), "{stem}");
    }
}

#[test]
fn an_undated_revision_gets_the_document_date_or_the_epoch() {
    use compose::{Revision, RevisionKind};
    for modified in [None, Some("2024-05-01T10:30:00Z")] {
        let mut doc = Document {
            body: vec![Block::Paragraph(Paragraph {
                inlines: vec![Inline::Text {
                    text: "added".into(),
                    props: RunProps {
                        revision: Some(Revision {
                            kind: RevisionKind::Inserted,
                            author: "Ada".into(),
                            date: None,
                        }),
                        ..Default::default()
                    },
                }],
                ..Default::default()
            })],
            ..Default::default()
        };
        doc.metadata.modified = modified.map(|m| m.parse().unwrap());
        let out = convert(&docx(&doc), FileFormat::Odt, &Options::new()).unwrap();
        assert!(
            out.report
                .findings_in(Category::TrackedChanges)
                .any(|f| f.reason == Reason::Approximated)
        );
        let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
        let content = String::from_utf8(package.get_file("content.xml").unwrap()).unwrap();
        let date = modified.unwrap_or("1970-01-01T00:00:00");
        assert!(
            content.contains(&format!(
                "<dc:creator>Ada</dc:creator><dc:date>{date}</dc:date></office:change-info>"
            )),
            "{content}"
        );
    }
}

#[test]
fn a_header_repeated_on_two_master_pages_keeps_unique_bookmarks_and_paired_annotations() {
    use compose::{Comment, HeaderFooterSet, Section, SectionProps};
    let header = Paragraph {
        inlines: vec![
            Inline::BookmarkStart {
                id: 3,
                name: "heading_mark".into(),
            },
            Inline::CommentStart { index: 0 },
            Inline::Text {
                text: "header text".into(),
                props: Default::default(),
            },
            Inline::CommentEnd { index: 0 },
            Inline::CommentReference {
                index: 0,
                props: Default::default(),
            },
            Inline::BookmarkEnd { id: 3 },
        ],
        ..Default::default()
    };
    let doc = Document {
        body: vec![paragraph("portrait"), paragraph("landscape")],
        comments: vec![Comment {
            author: "Ada".into(),
            initials: "A".into(),
            date: None,
            blocks: vec![paragraph("note on the header")],
        }],
        sections: vec![
            Section {
                end: 1,
                props: SectionProps::default(),
                headers: HeaderFooterSet {
                    default: Some(vec![Block::Paragraph(header)]),
                    ..Default::default()
                },
                footers: Default::default(),
            },
            Section {
                end: 2,
                props: SectionProps {
                    landscape: true,
                    page_width: 15840,
                    page_height: 12240,
                    ..Default::default()
                },
                headers: Default::default(),
                footers: Default::default(),
            },
        ],
        ..Default::default()
    };
    let out = convert(&docx(&doc), FileFormat::Odt, &Options::new()).unwrap();
    assert_eq!(out.report.findings_in(Category::Bookmarks).count(), 0);
    assert_eq!(out.report.findings_in(Category::Comments).count(), 0);
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
    let styles = String::from_utf8(package.get_file("styles.xml").unwrap()).unwrap();
    let masters: Vec<&str> = styles
        .split("<style:master-page ")
        .skip(1)
        .map(|m| &m[..m.find("</style:master-page>").unwrap()])
        .collect();
    assert_eq!(masters.len(), 2);
    for master in &masters {
        assert!(master.contains("header text"));
        assert_eq!(
            master.matches("<office:annotation ").count(),
            master.matches("<office:annotation-end ").count()
        );
    }
    assert_eq!(styles.matches("<office:annotation ").count(), 1);
    for tag in ["<text:bookmark-start ", "<text:bookmark-end "] {
        assert_eq!(
            styles
                .matches(&format!("{tag}text:name=\"heading_mark\""))
                .count(),
            1
        );
    }
}

#[test]
fn endnotes_follow_the_text_and_only_a_continuous_break_balances_columns() {
    use compose::{Columns, Section, SectionProps, SectionStart};
    let columns = Columns {
        count: 2,
        ..Default::default()
    };
    let doc = Document {
        body: vec![paragraph("balanced"), paragraph("filled in order")],
        sections: vec![
            Section {
                end: 1,
                props: SectionProps {
                    columns: columns.clone(),
                    ..Default::default()
                },
                headers: Default::default(),
                footers: Default::default(),
            },
            Section {
                end: 2,
                props: SectionProps {
                    start: SectionStart::Continuous,
                    columns,
                    ..Default::default()
                },
                headers: Default::default(),
                footers: Default::default(),
            },
        ],
        ..Default::default()
    };
    let out = convert(&docx(&doc), FileFormat::Odt, &Options::new()).unwrap();
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
    let content = String::from_utf8(package.get_file("content.xml").unwrap()).unwrap();
    let section_style = |name: &str| {
        let tag = "<text:section text:style-name=\"";
        let at = content.find(&format!("text:name=\"{name}\"")).unwrap();
        let start = content[..at].rfind(&tag).unwrap() + tag.len();
        let style = &content[start..start + content[start..].find('"').unwrap()];
        let def = format!("<style:style style:name=\"{style}\" style:family=\"section\"");
        let at = content.find(&def).unwrap();
        content[at..at + content[at..].find("</style:style>").unwrap()].to_owned()
    };
    assert!(!section_style("Section1").contains("dont-balance-text-columns"));
    assert!(section_style("Section2").contains("text:dont-balance-text-columns=\"true\""));
    assert!(package.get_file("settings.xml").is_err());

    let path = common::corpus_root().join("word/word-tables-layout.docx");
    let out = convert(&common::read(&path), FileFormat::Odt, &Options::new()).unwrap();
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(out.output).unwrap();
    let settings = String::from_utf8(package.get_file("settings.xml").unwrap()).unwrap();
    assert!(settings.contains(
        "<config:config-item config:name=\"ContinuousEndnotes\" config:type=\"boolean\">true</config:config-item>"
    ));
    assert!(settings.contains("xmlns:ooo=\"http://openoffice.org/2004/office\""));
}

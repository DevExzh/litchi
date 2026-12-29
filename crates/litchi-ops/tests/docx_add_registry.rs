//! Exercise every DOCX property advertised for `add` through the public API.
#![cfg(feature = "docx")]

use std::io::{Cursor, Write as _};

use litchi_core::FileFormat;
use litchi_ops::capabilities::Capabilities;
use litchi_ops::value::{Color, Length};
use litchi_ops::{File, NewNode, OpenOptions, Props, SourceMode};

#[path = "support/paragraph_frame.rs"]
mod paragraph_frame;

const WORD_MAIN: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

const INITIAL_RUN_KEYS: &[&str] = &[
    "font",
    "rtl",
    "vertAlign",
    "font.latin",
    "font.ascii",
    "font.hAnsi",
    "font.ea",
    "font.asciiTheme",
    "font.hAnsiTheme",
    "font.eaTheme",
    "font.csTheme",
    "font.hint",
    "lang.latin",
    "lang.ea",
    "lang.cs",
    "size",
    "bold",
    "italic",
    "font.cs",
    "size.cs",
    "bold.cs",
    "italic.cs",
    "color",
    "underline",
    "underline.color",
    "strike",
    "highlight",
    "caps",
    "smallcaps",
    "dstrike",
    "vanish",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noproof",
    "superscript",
    "subscript",
    "position",
    "charSpacing",
    "textOutline",
    "textFill",
    "w14shadow",
    "w14glow",
    "w14reflection",
    "rStyle",
];

/// The initial-run properties that `set` also applies to every run of a
/// paragraph; the others stay add-only.
const SETTABLE_RUN_KEYS: &[&str] = &[
    "font",
    "size",
    "bold",
    "italic",
    "color",
    "underline",
    "strike",
    "highlight",
    "textOutline",
    "textFill",
    "w14shadow",
    "w14glow",
    "w14reflection",
];

/// The initial-run properties that a paragraph also reads, when all its runs
/// agree, and that `set` applies to every run.
const READABLE_RUN_KEYS: &[&str] = &[
    "font.latin",
    "font.ea",
    "font.cs",
    "font.asciiTheme",
    "font.hAnsiTheme",
    "font.eaTheme",
    "font.csTheme",
    "size.cs",
    "bold.cs",
    "italic.cs",
    "underline.color",
    "rStyle",
];

fn package(document: &str) -> Vec<u8> {
    let content_types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{WORD_MAIN}"/></Types>"#
    );
    let root_relationships = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, contents) in [
        ("[Content_Types].xml", content_types.as_str()),
        ("_rels/.rels", root_relationships),
        ("word/document.xml", document),
    ] {
        zip.start_file(name, options).expect("start fixture member");
        zip.write_all(contents.as_bytes())
            .expect("write fixture member");
    }
    zip.finish().expect("finish fixture package").into_inner()
}

fn fixture() -> Vec<u8> {
    package(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Existing</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#,
    )
}

fn open_source() -> File {
    litchi_ops::open_bytes(fixture()).expect("source-backed fixture")
}

fn open_eager() -> File {
    litchi_ops::open_bytes_with(
        fixture(),
        &OpenOptions::new().source_mode(SourceMode::Eager),
    )
    .expect("eager fixture")
}

fn reopen(bytes: Vec<u8>, eager: bool) -> File {
    if eager {
        litchi_ops::open_bytes_with(bytes, &OpenOptions::new().source_mode(SourceMode::Eager))
            .expect("reopen eager result")
    } else {
        litchi_ops::open_bytes(bytes).expect("reopen source result")
    }
}

fn insertion_sample(key: &str) -> Option<&'static str> {
    Some(match key {
        "revision.author" => "Ada",
        "revision.date" => "2026-05-25T10:15:00Z",
        "revision.id" => "9001",
        "revision.type" => "ins",
        _ => return None,
    })
}

/// Keep this table keyed by the capability names.  A newly advertised add
/// key without a representative value fails loudly instead of being silently
/// skipped by the test.
fn sample_props(kind: &str, key: &'static str) -> Props<'static> {
    if let Some(value) = insertion_sample(key) {
        return Props::from_wire([("text", "tracked"), (key, value)]);
    }
    if kind == "paragraph" {
        return match key {
            "text" => Props::new().with(litchi_ops::Key::wire(key), "added paragraph"),
            // `styleId` and `styleName` write the style too.
            "style" | "styleId" | "styleName" => {
                Props::new().with(litchi_ops::Key::wire(key), "Title")
            },
            _ if key == "border" || key.starts_with("border.") || key.starts_with("pbdr.") => {
                Props::new().with(litchi_ops::Key::wire(key), "double;12;226699;3")
            },
            "shading" | "fill" | "shading.fill" | "shading.color" | "shading.foreground" => {
                Props::new().with(litchi_ops::Key::wire(key), Color::rgb(34, 102, 153))
            },
            "shading.val" => Props::new().with(litchi_ops::Key::wire(key), "pct20"),
            "shading.pattern" => Props::new().with(litchi_ops::Key::wire(key), 4),
            "shd" => Props::new().with(litchi_ops::Key::wire(key), "pct20;226699;990011"),
            "align" => Props::new().with(litchi_ops::Key::wire(key), "right"),
            "spaceBefore" | "spaceAfter" => {
                Props::new().with(litchi_ops::Key::wire(key), Length::from_points(6))
            },
            "lineSpacing" => Props::new().with(litchi_ops::Key::wire(key), "1.15x"),
            "lineRule" => Props::new().with(litchi_ops::Key::wire(key), "exact"),
            "spaceBeforeLines" | "spaceAfterLines" => {
                Props::new().with(litchi_ops::Key::wire(key), 1)
            },
            "spaceBeforeAuto" | "spaceAfterAuto" => {
                Props::new().with(litchi_ops::Key::wire(key), true)
            },
            "firstLineIndent" | "hangingIndent" | "indent" | "rightIndent" => {
                Props::new().with(litchi_ops::Key::wire(key), Length::from_points(1))
            },
            "firstLineChars" | "hangingChars" | "leftChars" | "rightChars" => {
                Props::new().with(litchi_ops::Key::wire(key), 1)
            },
            "tabs" => Props::new().with(litchi_ops::Key::wire(key), "720,1440"),
            "textAlignment" => Props::new().with(litchi_ops::Key::wire(key), "center"),
            "textDirection" => Props::new().with(litchi_ops::Key::wire(key), "tbRl"),
            "textboxTightWrap" => Props::new().with(litchi_ops::Key::wire(key), "allLines"),
            _ if key.starts_with("framePr.") => paragraph_frame::sample(key),
            "markRPr.kern" => Props::new().with(litchi_ops::Key::wire(key), 22),
            "markRPr.rtl"
            | "suppressLineNumbers"
            | "suppressAutoHyphens"
            | "kinsoku"
            | "wordWrap"
            | "overflowPunct"
            | "topLinePunct"
            | "autoSpaceDE"
            | "autoSpaceDN"
            | "adjustRightInd"
            | "snapToGrid"
            | "mirrorIndents"
            | "suppressOverlap"
            | "keepNext"
            | "keepLines"
            | "pageBreakBefore"
            | "widowControl" => Props::new().with(litchi_ops::Key::wire(key), true),
            "direction" => Props::new().with(litchi_ops::Key::wire(key), "rtl"),
            "contextualSpacing" => Props::new().with(litchi_ops::Key::wire(key), true),
            "numId" => Props::new().with(litchi_ops::Key::wire(key), "9"),
            "numLevel" => Props::new().with(litchi_ops::Key::wire(key), "1"),
            "outlineLvl" => Props::new().with(litchi_ops::Key::wire(key), 1),
            // A new paragraph joins a new list.
            "listStyle" => Props::new().with(litchi_ops::Key::wire(key), "bullet"),
            "start" => Props::new().with(litchi_ops::Key::wire(key), 3),
            _ if INITIAL_RUN_KEYS.contains(&key) || key.starts_with("markRPr.") => {
                sample_run_props(key)
            },
            _ => panic!("unhandled advertised DOCX paragraph add property {key}"),
        };
    }
    assert_eq!(
        kind, "run",
        "the add liveness table only covers paragraph/run"
    );
    sample_run_props(key)
}

fn sample_run_props(key: &'static str) -> Props<'static> {
    match key.strip_prefix("markRPr.").unwrap_or(key) {
        "text" => Props::new().with(litchi_ops::Key::wire(key), "added run"),
        "kern" => Props::new().with(litchi_ops::Key::wire(key), 28),
        "em" => Props::new().with(litchi_ops::Key::wire(key), "dot"),
        "vertAlign" => Props::new().with(litchi_ops::Key::wire(key), "sub"),
        "bdr" => Props::new().with(litchi_ops::Key::wire(key), "single;8;667788"),
        "textOutline" => Props::new().with(litchi_ops::Key::wire(key), "1pt;#FF0000"),
        "textFill" => Props::new().with(litchi_ops::Key::wire(key), "#FF0000;#0000FF;90"),
        "w14shadow" => Props::new().with(litchi_ops::Key::wire(key), "#000000;4;45;3;40"),
        "w14glow" => Props::new().with(litchi_ops::Key::wire(key), "#4472C4;8;75"),
        "w14reflection" => Props::new().with(litchi_ops::Key::wire(key), "half"),
        "fill" | "shading" => Props::new().with(litchi_ops::Key::wire(key), "#112233"),
        "rtl" | "snapToGrid" | "specVanish" => Props::new().with(litchi_ops::Key::wire(key), true),
        "font" | "font.latin" | "font.ascii" | "font.hAnsi" | "font.ea" | "font.cs" => {
            Props::new().with(litchi_ops::Key::wire(key), "Arial")
        },
        "font.asciiTheme" | "font.hAnsiTheme" | "font.eaTheme" | "font.csTheme" => {
            Props::new().with(litchi_ops::Key::wire(key), "minorAscii")
        },
        "font.hint" => Props::new().with(litchi_ops::Key::wire(key), "default"),
        "lang.latin" | "lang.ea" | "lang.cs" => {
            Props::new().with(litchi_ops::Key::wire(key), "en-US")
        },
        "size" | "size.cs" => {
            Props::new().with(litchi_ops::Key::wire(key), Length::from_points(14))
        },
        "bold" | "italic" | "bold.cs" | "italic.cs" | "strike" | "caps" | "smallcaps"
        | "dstrike" | "vanish" | "outline" | "shadow" | "emboss" | "imprint" | "noproof"
        | "superscript" | "subscript" => Props::new().with(litchi_ops::Key::wire(key), true),
        "color" | "underline.color" => {
            Props::new().with(litchi_ops::Key::wire(key), Color::rgb(0x1F, 0x4E, 0x79))
        },
        "underline" => Props::new().with(litchi_ops::Key::wire(key), "single"),
        "highlight" => Props::new().with(litchi_ops::Key::wire(key), "yellow"),
        "direction" => Props::new().with(litchi_ops::Key::wire(key), "rtl"),
        "position" | "charSpacing" => {
            Props::new().with(litchi_ops::Key::wire(key), Length::from_points(1))
        },
        "rStyle" => Props::new().with(litchi_ops::Key::wire(key), "Emphasis"),
        _ => panic!("unhandled advertised DOCX run add property {key}"),
    }
}

fn format_contains(file: &File, path: &str, key: &str) -> bool {
    file.get(path)
        .unwrap_or_else(|error| panic!("{path}: {error}"))
        .view()
        .format()
        .unwrap_or_else(|error| panic!("{path} format: {error}"))
        .any(|property| property.key() == key)
}

fn assert_added(file: &File, path: &str, kind: &str, key: &str) {
    let node = file
        .get(path)
        .unwrap_or_else(|error| panic!("{path} after adding {key}: {error}"));
    if let Some(expected) = insertion_sample(key) {
        let parent = if kind == "paragraph" {
            path
        } else {
            "/body/p[1]"
        };
        let marker = file.get(format!("{parent}/ins[1]").as_str()).unwrap();
        let name = key.strip_prefix("revision.").unwrap();
        let actual = marker
            .view()
            .format()
            .unwrap()
            .find(|prop| prop.key() == name)
            .unwrap()
            .to_string();
        assert_eq!(actual, expected, "{key} at {path}");
        assert_eq!(node.view().text().unwrap().as_deref(), Some("tracked"));
    } else if key == "font" {
        let path = if kind == "paragraph" {
            format!("{path}/r[1]")
        } else {
            path.to_owned()
        };
        for slot in ["font.latin", "font.ea"] {
            assert!(format_contains(file, &path, slot));
        }
    } else if key == "border" && kind == "paragraph" {
        for side in ["top", "right", "bottom", "left"] {
            assert!(format_contains(file, path, &format!("border.{side}")));
        }
    } else if key == "shading" && kind == "run" {
        assert!(format_contains(file, path, "fill"));
    } else if key == "text" {
        let actual = node
            .view()
            .text()
            .unwrap_or_else(|error| panic!("{path} text after adding {key}: {error}"))
            .map(|value| value.into_owned())
            .unwrap_or_default();
        let expected = if kind == "paragraph" {
            "added paragraph"
        } else {
            "added run"
        };
        assert_eq!(actual, expected, "{path} text after adding {key}");
    } else if kind == "paragraph" && INITIAL_RUN_KEYS.contains(&key) {
        let run_path = format!("{path}/r[1]");
        assert!(
            format_contains(file, &run_path, key),
            "initial-run property {key} was not emitted at {run_path}"
        );
        assert_eq!(
            format_contains(file, path, key),
            READABLE_RUN_KEYS.contains(&key),
            "initial-run property {key} at {path}"
        );
    } else if matches!(key, "style" | "styleId" | "styleName") {
        // `styleName` reads a display name only through a styles part,
        // which the fixture lacks; the style id is written either way.
        assert_eq!(
            node.view()
                .style()
                .unwrap_or_else(|error| panic!("{path} style: {error}")),
            Some("Title".into()),
            "paragraph style after adding {key}"
        );
    } else {
        assert!(
            format_contains(file, path, key),
            "property {key} was not emitted at {path}"
        );
    }
}

#[test]
fn every_advertised_docx_add_property_is_live_for_source_and_eager_owners() {
    let capabilities = Capabilities::of(FileFormat::Docx);
    let paragraph = capabilities
        .element(litchi_ops::ElementKind::Paragraph)
        .expect("DOCX paragraph capability");
    for key in INITIAL_RUN_KEYS {
        let property = paragraph
            .property(litchi_ops::Key::wire(*key))
            .unwrap_or_else(|| panic!("missing paragraph initial-run property {key}"));
        assert!(property.add(), "paragraph {key} is not add-capable");
        let readable = READABLE_RUN_KEYS.contains(key);
        assert_eq!(property.get(), readable, "paragraph {key} in get");
        assert_eq!(
            property.set(),
            readable || SETTABLE_RUN_KEYS.contains(key),
            "paragraph {key}"
        );
    }

    let openers: [(&str, fn() -> File, bool); 2] =
        [("source", open_source, false), ("eager", open_eager, true)];
    for (mode, open, eager) in openers {
        for (kind, parent) in [("paragraph", "/body"), ("run", "/body/p[1]")] {
            let element = capabilities
                .element_named(kind)
                .unwrap_or_else(|| panic!("missing DOCX {kind} capability"));
            let addable: Vec<_> = element
                .properties()
                .filter(|property| property.add())
                .collect();
            assert!(!addable.is_empty(), "DOCX {kind} has no add properties");
            for property in addable {
                let key = property.name();
                let original = open();
                let added = original
                    .add(
                        parent,
                        NewNode::wire(kind)
                            .with_props(sample_props(kind, key))
                            .unwrap_or_else(|error| panic!("{mode} {kind} {key}: {error}")),
                    )
                    .unwrap_or_else(|error| panic!("{mode} {kind} {key}: add failed: {error}"));
                let path = added.path.to_string();
                assert_eq!(
                    path,
                    if kind == "paragraph" {
                        "/body/p[2]"
                    } else {
                        "/body/p[1]/r[2]"
                    },
                    "{mode} {kind} {key}: canonical path"
                );
                let updated = added.into_file();
                assert_added(&updated, &path, kind, key);
                let reopened = reopen(
                    updated
                        .to_bytes()
                        .unwrap_or_else(|error| panic!("{mode} {kind} {key}: publish: {error}")),
                    eager,
                );
                assert_added(&reopened, &path, kind, key);
            }
        }
    }
}

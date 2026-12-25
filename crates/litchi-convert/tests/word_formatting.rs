//! Formatting that must survive a conversion between the word-processing
//! formats, or be named in the report.
#![cfg(all(feature = "word", feature = "odt", feature = "rtf"))]

use litchi_convert::{FileFormat, Options, Report, convert};
use litchi_docx::compose::{
    self, Block, Document, Fonts, Inline, LevelAlignment, LevelSuffix, LevelText, ListDefinition,
    ListInstance, ListKind, ListLevel, NumberFormat, NumberingRef, ParaProps, Paragraph, RunProps,
    Style, StyleKind,
};

const FORMATS: [FileFormat; 4] = [
    FileFormat::Docx,
    FileFormat::Doc,
    FileFormat::Rtf,
    FileFormat::Odt,
];

fn paragraph(text: &str, props: ParaProps) -> Paragraph {
    Paragraph {
        props,
        inlines: vec![Inline::Text {
            text: text.to_owned(),
            props: RunProps::default(),
        }],
        ..Paragraph::default()
    }
}

fn docx(document: &Document) -> Vec<u8> {
    compose::write(document)
        .unwrap()
        .package
        .to_bytes()
        .unwrap()
}

fn read(docx: &[u8]) -> Document {
    compose::read(&litchi_docx::Package::from_bytes(docx).unwrap())
        .unwrap()
        .0
}

/// Converts and reads the result back through DOCX.
fn through(source: &[u8], target: FileFormat) -> (Document, Report) {
    let converted = convert(source, target, &Options::new()).unwrap();
    let docx = if target == FileFormat::Docx {
        converted.output
    } else {
        convert(&converted.output, FileFormat::Docx, &Options::new())
            .unwrap()
            .output
    };
    (read(&docx), converted.report)
}

fn paragraphs(document: &Document) -> Vec<&Paragraph> {
    document
        .body
        .iter()
        .filter_map(|block| match block {
            Block::Paragraph(paragraph) if !paragraph.inlines.is_empty() => Some(paragraph),
            _ => None,
        })
        .collect()
}

/// The four formats of `document`: itself as DOCX and its conversions.
fn sources(document: &Document) -> [(FileFormat, Vec<u8>); 4] {
    let docx = docx(document);
    FORMATS.map(|format| {
        let bytes = if format == FileFormat::Docx {
            docx.clone()
        } else {
            convert(&docx, format, &Options::new()).unwrap().output
        };
        (format, bytes)
    })
}

/// A two-level list, and a style with an indent of its own.
fn list_document() -> Document {
    let level = |format, text, left, first| ListLevel {
        start: 1,
        format: NumberFormat(format),
        text,
        alignment: LevelAlignment::Left,
        suffix: LevelSuffix::Tab,
        restart_after: None,
        legal: false,
        style: None,
        paragraph: ParaProps {
            indent_left: Some(left),
            indent_first_line: Some(first),
            ..ParaProps::default()
        },
        run: RunProps::default(),
    };
    let numbered = ListLevel {
        alignment: LevelAlignment::Right,
        suffix: LevelSuffix::Space,
        run: RunProps {
            italic: Some(true),
            fonts: Fonts {
                ascii: Some("Arial".into()),
                high_ansi: Some("Arial".into()),
                ..Fonts::default()
            },
            ..RunProps::default()
        },
        ..level(
            0,
            vec![LevelText::Level(0), LevelText::Literal(")".into())],
            900,
            -400,
        )
    };
    let bullet = ListLevel {
        run: RunProps {
            fonts: Fonts {
                ascii: Some("Symbol".into()),
                high_ansi: Some("Symbol".into()),
                ..Fonts::default()
            },
            ..RunProps::default()
        },
        ..level(23, vec![LevelText::Literal("\u{f0b7}".into())], 1800, -300)
    };
    let mut document = Document::default();
    document.styles.push(Style {
        id: "Inset".into(),
        name: "Inset".into(),
        kind: StyleKind::Paragraph,
        based_on: None,
        next: None,
        linked: None,
        builtin: None,
        is_default: false,
        hidden: false,
        semi_hidden: false,
        unhide_when_used: false,
        quick_format: false,
        locked: false,
        priority: None,
        run: RunProps::default(),
        paragraph: ParaProps {
            indent_left: Some(720),
            ..ParaProps::default()
        },
        table: None,
    });
    document.numbering.definitions.push(ListDefinition {
        id: 7,
        template: None,
        kind: ListKind::Multi,
        levels: vec![numbered, bullet],
        name: None,
    });
    document.numbering.instances.push(ListInstance {
        definition: 0,
        start_overrides: Vec::new(),
    });
    let item = |level| ParaProps {
        numbering: Some(NumberingRef {
            instance: Some(0),
            level,
        }),
        ..ParaProps::default()
    };
    for (text, props) in [
        ("level", item(0)),
        ("nested", item(1)),
        (
            "over a style",
            ParaProps {
                style: Some(0),
                ..item(1)
            },
        ),
        (
            "own",
            ParaProps {
                indent_left: Some(3000),
                indent_first_line: Some(-200),
                ..item(0)
            },
        ),
    ] {
        document.body.push(Block::Paragraph(paragraph(text, props)));
    }
    document
}

fn level_of<'d>(document: &'d Document, paragraph: &Paragraph) -> &'d ListLevel {
    let numbering = paragraph.props.numbering.expect("numbered");
    let instance = &document.numbering.instances[numbering.instance.expect("in a list")];
    &document.numbering.definitions[instance.definition].levels[usize::from(numbering.level)]
}

#[test]
fn list_levels_place_and_format_their_paragraphs_in_every_format() {
    for (from, bytes) in sources(&list_document()) {
        for to in FORMATS.into_iter().filter(|to| *to != from) {
            let (document, _) = through(&bytes, to);
            let items = paragraphs(&document);
            let placed: Vec<_> = items
                .iter()
                .map(|item| {
                    let level = &level_of(&document, item).paragraph;
                    (
                        item.props.indent_left.or(level.indent_left),
                        item.props.indent_first_line.or(level.indent_first_line),
                    )
                })
                .collect();
            assert_eq!(
                placed,
                [
                    (Some(900), Some(-400)),
                    (Some(1800), Some(-300)),
                    (Some(1800), Some(-300)),
                    (Some(3000), Some(-200)),
                ],
                "{from:?} to {to:?}"
            );
            let number = level_of(&document, items[0]);
            assert_eq!(
                number.alignment,
                LevelAlignment::Right,
                "{from:?} to {to:?}"
            );
            assert_eq!(number.suffix, LevelSuffix::Space, "{from:?} to {to:?}");
            assert_eq!(number.run.italic, Some(true), "{from:?} to {to:?}");
            assert_eq!(
                number.run.fonts.ascii.as_deref(),
                Some("Arial"),
                "{from:?} to {to:?}"
            );
            let bullet = level_of(&document, items[1]);
            assert_eq!(bullet.format, NumberFormat(23), "{from:?} to {to:?}");
            assert_eq!(
                bullet.text,
                [LevelText::Literal("\u{f0b7}".into())],
                "{from:?} to {to:?}"
            );
            assert_eq!(
                bullet.run.fonts.ascii.as_deref(),
                Some("Symbol"),
                "{from:?} to {to:?}"
            );
        }
    }
}

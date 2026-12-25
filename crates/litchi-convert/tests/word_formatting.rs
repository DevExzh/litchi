//! Formatting that must survive a conversion between the word-processing
//! formats, or be named in the report.
#![cfg(all(feature = "word", feature = "odt", feature = "rtf"))]

use litchi_convert::{FileFormat, Options, Report, convert};
use litchi_docx::compose::{
    self, Block, Border, BorderStyle, Cell, CellMargins, CellProps, CellVerticalAlign, Document,
    Fonts, Highlight, Inline, LevelAlignment, LevelSuffix, LevelText, ListDefinition, ListInstance,
    ListKind, ListLevel, NumberFormat, NumberingRef, ParaProps, Paragraph, Row, RunProps, Shading,
    ShadingPattern, Style, StyleKind, Table, TableBorders, TableProps, VerticalMerge,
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

fn style(name: &str, kind: StyleKind) -> Style {
    Style {
        id: name.into(),
        name: name.into(),
        kind,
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
        paragraph: ParaProps::default(),
        table: None,
    }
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
        paragraph: ParaProps {
            indent_left: Some(720),
            ..ParaProps::default()
        },
        ..style("Inset", StyleKind::Paragraph)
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

const fn line(style: BorderStyle, width: u8) -> Border {
    Border {
        style,
        width,
        space: 0,
        color: Some(litchi_core::RGBColor::new(200, 30, 30)),
        shadow: false,
    }
}

/// Three rows whose borders and margins come from a table style and its
/// parent. The first cell sets its own, and the last column is merged.
fn table_document() -> Document {
    let mut document = Document::default();
    document.styles.push(Style {
        table: Some(TableProps {
            borders: TableBorders {
                top: Some(line(BorderStyle::Double, 6)),
                left: Some(line(BorderStyle::Single, 8)),
                bottom: Some(line(BorderStyle::Single, 12)),
                right: Some(line(BorderStyle::Dotted, 8)),
                ..TableBorders::default()
            },
            cell_margins: CellMargins {
                left: Some(140),
                right: Some(160),
                ..CellMargins::default()
            },
            ..TableProps::default()
        }),
        ..style("Framed", StyleKind::Table)
    });
    document.styles.push(Style {
        based_on: Some(0),
        table: Some(TableProps {
            borders: TableBorders {
                inside_horizontal: Some(line(BorderStyle::Dashed, 4)),
                inside_vertical: Some(line(BorderStyle::Single, 4)),
                ..TableBorders::default()
            },
            ..TableProps::default()
        }),
        ..style("Framed Grid", StyleKind::Table)
    });
    let rows = (0..3)
        .map(|row| Row {
            cells: (0..2)
                .map(|column| {
                    let mut props = CellProps {
                        grid_span: 1,
                        width: Some(2000),
                        ..CellProps::default()
                    };
                    if column == 1 {
                        props.vertical_merge = Some(if row == 0 {
                            VerticalMerge::Restart
                        } else {
                            VerticalMerge::Continue
                        });
                    } else if row == 0 {
                        props.borders.bottom = Some(line(BorderStyle::Single, 24));
                        props.margins.left = Some(300);
                        props.vertical_align = Some(CellVerticalAlign::Bottom);
                        props.shading = Some(Shading {
                            color: None,
                            fill: Some(litchi_core::RGBColor::new(250, 240, 200)),
                            pattern: ShadingPattern(0),
                        });
                    }
                    Cell {
                        props,
                        blocks: vec![Block::Paragraph(paragraph("cell", ParaProps::default()))],
                    }
                })
                .collect(),
            ..Row::default()
        })
        .collect();
    document.body = vec![
        Block::Table(Table {
            props: TableProps {
                style: Some(1),
                ..TableProps::default()
            },
            grid: vec![2000, 2000],
            rows,
        }),
        Block::Paragraph(paragraph("end", ParaProps::default())),
    ];
    document
}

/// The lines around a cell: its own, or those of the table.
fn lines(table: &Table, row: usize, column: usize) -> [Option<(BorderStyle, u8)>; 4] {
    let (own, all) = (
        table.rows[row].cells[column].props.borders,
        table.props.borders,
    );
    let (last_row, last_column) = (row + 1 == table.rows.len(), column == 1);
    let inherited = |edge, outer, inside| if edge { outer } else { inside };
    [
        own.top
            .or(inherited(row == 0, all.top, all.inside_horizontal)),
        own.left
            .or(inherited(column == 0, all.left, all.inside_vertical)),
        own.bottom
            .or(inherited(last_row, all.bottom, all.inside_horizontal)),
        own.right
            .or(inherited(last_column, all.right, all.inside_vertical)),
    ]
    .map(|line| line.map(|line| (line.style, line.width)))
}

#[test]
fn table_formatting_comes_from_the_style_the_table_and_the_cell_in_every_format() {
    use BorderStyle::{Dashed, Dotted, Double, Single};
    for (from, bytes) in sources(&table_document()) {
        for to in FORMATS.into_iter().filter(|to| *to != from) {
            let (document, _) = through(&bytes, to);
            let Some(Block::Table(mut table)) = document.body.into_iter().next() else {
                panic!("{from:?} to {to:?} lost the table");
            };
            // The styles come back as DOCX table styles only from DOCX.
            if let Some(style) = table
                .props
                .style
                .and_then(|style| document.styles[style].table.clone())
                && table.props.borders.is_empty()
            {
                table.props.borders = style.borders;
            }
            let route = format!("{from:?} to {to:?}");
            assert_eq!(
                lines(&table, 0, 0),
                [
                    Some((Double, 6)),
                    Some((Single, 8)),
                    Some((Single, 24)),
                    Some((Single, 4)),
                ],
                "{route}"
            );
            assert_eq!(
                lines(&table, 2, 0),
                [
                    Some((Dashed, 4)),
                    Some((Single, 8)),
                    Some((Single, 12)),
                    Some((Single, 4)),
                ],
                "{route}"
            );
            assert_eq!(lines(&table, 0, 1)[3], Some((Dotted, 8)), "{route}");
            let margin = |row: usize| {
                let own = table.rows[row].cells[0].props.margins;
                let all = table.props.cell_margins;
                (own.left.or(all.left), own.right.or(all.right))
            };
            assert_eq!(margin(0), (Some(300), Some(160)), "{route}");
            assert_eq!(margin(1), (Some(140), Some(160)), "{route}");
            let first = table.rows[0].cells[0].props;
            assert_eq!(
                first.vertical_align,
                Some(CellVerticalAlign::Bottom),
                "{route}"
            );
            assert_eq!(
                first.shading.and_then(|shading| shading.fill),
                Some(litchi_core::RGBColor::new(250, 240, 200)),
                "{route}"
            );
            let merges: Vec<_> = table
                .rows
                .iter()
                .map(|row| row.cells[1].props.vertical_merge)
                .collect();
            assert_eq!(
                merges,
                [
                    Some(VerticalMerge::Restart),
                    Some(VerticalMerge::Continue),
                    Some(VerticalMerge::Continue),
                ],
                "{route}"
            );
        }
    }
}

#[test]
fn a_merged_cell_keeps_its_outer_lines_and_shading_in_every_format() {
    let mut document = table_document();
    let Block::Table(table) = &mut document.body[0] else {
        unreachable!("the document starts with its table");
    };
    table.rows.truncate(2);
    table.rows[1].cells[1].props.vertical_merge = None;
    let row = &mut table.rows[0];
    row.cells.truncate(1);
    row.cells[0].props.grid_span = 2;
    row.cells[0].props.width = Some(4000);
    row.cells[0].props.borders.right = Some(line(BorderStyle::Double, 12));
    for (from, bytes) in sources(&document) {
        for to in FORMATS.into_iter().filter(|to| *to != from) {
            let (document, _) = through(&bytes, to);
            let Some(Block::Table(table)) = document.body.first() else {
                panic!("{from:?} to {to:?} lost the table");
            };
            let [cell] = table.rows[0].cells.as_slice() else {
                panic!("{from:?} to {to:?} split the merged cell");
            };
            assert_eq!(cell.props.grid_span, 2, "{from:?} to {to:?}");
            assert_eq!(
                cell.props
                    .borders
                    .right
                    .map(|line| (line.style, line.width)),
                Some((BorderStyle::Double, 12)),
                "{from:?} to {to:?}"
            );
            assert!(cell.props.shading.is_some(), "{from:?} to {to:?}");
        }
    }
}

/// The runs of a document with one paragraph, by their text.
fn run_props(document: &Document, text: &str) -> RunProps {
    paragraphs(document)
        .into_iter()
        .flat_map(|paragraph| &paragraph.inlines)
        .find_map(|inline| match inline {
            Inline::Text { text: own, props } if own.contains(text) => Some(props.clone()),
            _ => None,
        })
        .unwrap_or_else(|| panic!("the run {text} was lost"))
}

fn runs_document(runs: &[(&str, RunProps)]) -> Document {
    Document {
        body: vec![Block::Paragraph(Paragraph {
            inlines: runs
                .iter()
                .map(|(text, props)| Inline::Text {
                    text: (*text).to_owned(),
                    props: props.clone(),
                })
                .collect(),
            ..Paragraph::default()
        })],
        ..Document::default()
    }
}

#[test]
fn text_backgrounds_and_relief_keep_their_kind_in_every_format() {
    let fill = litchi_core::RGBColor::new(250, 240, 200);
    let runs = [
        (
            "marked",
            RunProps {
                highlight: Some(Highlight::Yellow),
                ..RunProps::default()
            },
        ),
        (
            "shaded",
            RunProps {
                shading: Some(Shading {
                    color: None,
                    fill: Some(fill),
                    pattern: ShadingPattern(0),
                }),
                ..RunProps::default()
            },
        ),
        (
            "raised",
            RunProps {
                emboss: Some(true),
                ..RunProps::default()
            },
        ),
        (
            "sunken",
            RunProps {
                imprint: Some(true),
                ..RunProps::default()
            },
        ),
    ];
    for (from, bytes) in sources(&runs_document(&runs)) {
        for to in FORMATS.into_iter().filter(|to| *to != from) {
            let route = format!("{from:?} to {to:?}");
            let (document, _) = through(&bytes, to);
            let marked = run_props(&document, "marked");
            assert_eq!(marked.highlight, Some(Highlight::Yellow), "{route}");
            assert_eq!(marked.shading.and_then(|value| value.fill), None, "{route}");
            assert_eq!(run_props(&document, "raised").emboss, Some(true), "{route}");
            assert_eq!(
                run_props(&document, "sunken").imprint,
                Some(true),
                "{route}"
            );
        }
    }
}

#[test]
fn a_doc_run_does_not_switch_off_the_other_kind_of_strike_or_capitals() {
    for (text, on) in [
        ("struck", r"\strike\striked0\b0"),
        ("double", r"\strike0\striked1"),
        ("small", r"\scaps\caps0"),
        ("large", r"\scaps0\caps"),
    ] {
        let rtf = format!(r"{{\rtf1\ansi {{{on} {text}}}}}");
        let doc = convert(rtf.as_bytes(), FileFormat::Doc, &Options::new())
            .unwrap()
            .output;
        let props = run_props(&through(&doc, FileFormat::Docx).0, text);
        let held = [
            props.strike,
            props.double_strike,
            props.small_caps,
            props.caps,
        ];
        assert!(!held.contains(&Some(false)), "{text}: {held:?}");
        assert_eq!(held.iter().flatten().count(), 1, "{text}: {held:?}");
    }
}

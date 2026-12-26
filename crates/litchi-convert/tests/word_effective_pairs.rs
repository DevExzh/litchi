//! What a reader sees where a style, a table, a list or the direction of the
//! text decides it, through every pair of formats.
#![cfg(all(feature = "word", feature = "odt", feature = "rtf"))]

use litchi_convert::{FileFormat, OnLoss, Options, convert};
use litchi_docx::compose::*;

const FORMATS: &[FileFormat] = &[
    FileFormat::Docx,
    FileFormat::Doc,
    FileFormat::Rtf,
    FileFormat::Odt,
];

/// One situation, and what must be seen in every format.
struct Scenario {
    name: &'static str,
    document: Document,
    see: fn(&Document) -> String,
    expected: &'static str,
    /// The formats between which it shows.
    formats: &'static [FileFormat],
}

fn text(text: &str, props: ParaProps, run: RunProps) -> Block {
    Block::Paragraph(Paragraph {
        props,
        inlines: vec![Inline::Text {
            text: text.to_owned(),
            props: run,
        }],
        ..Paragraph::default()
    })
}

fn plain(name: &str) -> Block {
    text(name, ParaProps::default(), RunProps::default())
}

fn style(name: &str, kind: StyleKind) -> Style {
    Style {
        id: name.to_owned(),
        name: name.to_owned(),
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

fn cell(name: &str, grid_span: u16) -> Cell {
    Cell {
        props: CellProps {
            grid_span,
            width: Some(2000 * i32::from(grid_span)),
            ..CellProps::default()
        },
        blocks: vec![plain(name)],
    }
}

fn table(rows: Vec<Vec<Cell>>, props: TableProps) -> Block {
    Block::Table(Table {
        props,
        grid: vec![2000, 2000],
        rows: rows
            .into_iter()
            .map(|cells| Row {
                cells,
                ..Row::default()
            })
            .collect(),
    })
}

const LINE: Border = Border {
    style: BorderStyle::Single,
    width: 8,
    space: 1,
    color: None,
    shadow: false,
};

const NO_LINE: Border = Border {
    style: BorderStyle::None,
    width: 0,
    space: 0,
    color: None,
    shadow: false,
};

fn visible(line: Option<Border>) -> bool {
    line.is_some_and(|line| line.style != BorderStyle::None)
}

fn paragraphs(document: &Document) -> impl Iterator<Item = &Paragraph> {
    document.body.iter().filter_map(|block| match block {
        Block::Paragraph(paragraph) => Some(paragraph),
        Block::Table(_) => None,
    })
}

fn first_table(document: &Document) -> &Table {
    document
        .body
        .iter()
        .find_map(|block| match block {
            Block::Table(table) => Some(table),
            Block::Paragraph(_) => None,
        })
        .expect("a table")
}

/// The first value among a paragraph and the styles it is based on.
fn inherited<T>(
    document: &Document,
    paragraph: &Paragraph,
    get: impl Fn(&ParaProps, &RunProps) -> Option<T>,
) -> Option<T> {
    let run = paragraph
        .inlines
        .iter()
        .find_map(Inline::run_properties)
        .cloned()
        .unwrap_or_default();
    let mut value = get(&paragraph.props, &run);
    let mut next = paragraph.props.style.or_else(|| {
        document
            .styles
            .iter()
            .position(|style| style.is_default && style.kind == StyleKind::Paragraph)
    });
    while let (None, Some(index)) = (&value, next) {
        let style = &document.styles[index];
        value = get(&style.paragraph, &style.run);
        next = style.based_on;
    }
    value.or_else(|| get(&document.defaults.paragraph, &document.defaults.run))
}

fn words(paragraph: &Paragraph) -> String {
    paragraph
        .inlines
        .iter()
        .filter_map(|inline| match inline {
            Inline::Text { text, .. } => Some(text.as_str()),
            _ => None,
        })
        .collect()
}

fn see_paragraph_borders(document: &Document) -> String {
    paragraphs(document)
        .filter(|paragraph| !words(paragraph).is_empty())
        .map(|paragraph| {
            let line = |get: fn(&ParaProps) -> Option<Border>| {
                visible(inherited(document, paragraph, |props, _| get(props)))
            };
            format!(
                "{} {} {}; ",
                words(paragraph),
                line(|props| props.borders.top),
                line(|props| props.borders.bottom)
            )
        })
        .collect()
}

fn paragraph_borders() -> Scenario {
    let mut document = Document::default();
    let mut lines = style("Lines", StyleKind::Paragraph);
    lines.paragraph.borders.top = Some(LINE);
    lines.paragraph.borders.bottom = Some(LINE);
    document.styles = vec![lines];
    let mut props = ParaProps {
        style: Some(0),
        ..ParaProps::default()
    };
    document.body = vec![text("styled", props.clone(), RunProps::default())];
    props.borders.top = Some(NO_LINE);
    document.body.push(text("own", props, RunProps::default()));
    Scenario {
        name: "a paragraph border of the style switched off",
        document,
        see: see_paragraph_borders,
        expected: "styled true true; own false true; ",
        formats: FORMATS,
    }
}

fn see_cell_lines(document: &Document) -> String {
    let table = first_table(document);
    let all = table
        .props
        .style
        .and_then(|index| document.styles[index].table.as_ref())
        .map_or(TableBorders::default(), |style| style.borders);
    let own = table.props.borders;
    let cells = &table.rows[0].cells;
    let top = own.top.or(all.top);
    let inside = own.inside_vertical.or(all.inside_vertical);
    format!(
        "{} {} {}",
        visible(cells[0].props.borders.top.or(top)),
        visible(cells[1].props.borders.top.or(top)),
        visible(cells[0].props.borders.right.or(inside))
    )
}

fn cell_borders() -> Scenario {
    let mut document = Document::default();
    let mut grid = style("Grid", StyleKind::Table);
    grid.table = Some(TableProps {
        borders: TableBorders {
            top: Some(LINE),
            left: Some(LINE),
            bottom: Some(LINE),
            right: Some(LINE),
            inside_horizontal: Some(LINE),
            inside_vertical: Some(LINE),
        },
        ..TableProps::default()
    });
    document.styles = vec![grid];
    let mut first = cell("a", 1);
    first.props.borders.top = Some(NO_LINE);
    document.body = vec![
        table(
            vec![vec![first, cell("b", 1)]],
            TableProps {
                style: Some(0),
                ..TableProps::default()
            },
        ),
        plain("after"),
    ];
    Scenario {
        name: "a cell border of the table style switched off",
        document,
        see: see_cell_lines,
        expected: "false true true",
        formats: FORMATS,
    }
}

fn see_bold_cells(document: &Document) -> String {
    let table = first_table(document);
    let of_table = table
        .props
        .style
        .and_then(|index| document.styles[index].run.bold);
    table.rows[0]
        .cells
        .iter()
        .map(|cell| {
            let Block::Paragraph(paragraph) = &cell.blocks[0] else {
                panic!("a paragraph");
            };
            let own = inherited(document, paragraph, |_, run| run.bold);
            format!("{} ", own.or(of_table).unwrap_or(false))
        })
        .collect()
}

fn toggles() -> Scenario {
    let mut document = Document::default();
    let mut bold = style("Bold", StyleKind::Table);
    bold.run.bold = Some(true);
    bold.table = Some(TableProps::default());
    document.styles = vec![bold];
    let mut off = cell("b", 1);
    off.blocks = vec![text(
        "b",
        ParaProps::default(),
        RunProps {
            bold: Some(false),
            ..RunProps::default()
        },
    )];
    document.body = vec![
        table(
            vec![vec![cell("a", 1), off]],
            TableProps {
                style: Some(0),
                ..TableProps::default()
            },
        ),
        plain("after"),
    ];
    Scenario {
        name: "bold text of a table style",
        document,
        see: see_bold_cells,
        expected: "true false ",
        // The RTF reader keeps no character formatting in cells.
        formats: &[FileFormat::Docx, FileFormat::Doc, FileFormat::Odt],
    }
}

fn see_complex_text(document: &Document) -> String {
    paragraphs(document)
        .filter(|paragraph| !words(paragraph).is_empty())
        .map(|paragraph| {
            let on = |get: fn(&RunProps) -> Option<bool>| {
                inherited(document, paragraph, |_, run| get(run)).unwrap_or(false)
            };
            let size = |get: fn(&RunProps) -> Option<u16>| {
                inherited(document, paragraph, |_, run| get(run)).unwrap_or(0)
            };
            format!(
                "{} {} {} {}; ",
                on(|run| run.bold),
                on(|run| run.bold_cs),
                size(|run| run.size),
                size(|run| run.size_cs)
            )
        })
        .collect()
}

fn complex_text() -> Scenario {
    let mut document = Document::default();
    let run = |bold, bold_cs| RunProps {
        right_to_left: Some(true),
        bold: Some(bold),
        bold_cs: Some(bold_cs),
        size: Some(24),
        size_cs: Some(44),
        ..RunProps::default()
    };
    let bidi = ParaProps {
        bidi: Some(true),
        ..ParaProps::default()
    };
    document.body = vec![
        text("\u{5d0}\u{5d1}", bidi.clone(), run(false, true)),
        text("\u{5d2}\u{5d3}", bidi, run(true, false)),
    ];
    Scenario {
        name: "the formatting of right-to-left text",
        document,
        see: see_complex_text,
        expected: "false true 24 44; true false 24 44; ",
        formats: FORMATS,
    }
}

fn see_cells(document: &Document) -> String {
    let table = first_table(document);
    let mut seen = format!("{}: ", table.props.bidi_visual);
    for row in &table.rows {
        for cell in &row.cells {
            let Block::Paragraph(paragraph) = &cell.blocks[0] else {
                panic!("a paragraph");
            };
            seen += &format!("{}={} ", words(paragraph), cell.props.grid_span);
        }
        seen += "/ ";
    }
    seen
}

fn merged_cells(name: &'static str, bidi_visual: bool, expected: &'static str) -> Scenario {
    let document = Document {
        body: vec![
            table(
                vec![vec![cell("wide", 2)], vec![cell("a", 1), cell("b", 1)]],
                TableProps {
                    bidi_visual,
                    ..TableProps::default()
                },
            ),
            plain("after"),
        ],
        ..Document::default()
    };
    Scenario {
        name,
        document,
        see: see_cells,
        expected,
        formats: FORMATS,
    }
}

/// The number each item shows, counted as Word does.
fn see_numbers(document: &Document) -> String {
    let lists = &document.numbering;
    let mut counts = vec![None; lists.definitions.len()];
    let mut started = vec![false; lists.instances.len()];
    paragraphs(document)
        .filter_map(|paragraph| {
            let numbering = inherited(document, paragraph, |props, _| props.numbering)?;
            let index = numbering.instance?;
            let instance = &lists.instances[index];
            let own = instance
                .start_overrides
                .iter()
                .find(|(level, _)| *level == numbering.level)
                .map(|(_, start)| *start);
            let level =
                &lists.definitions[instance.definition].levels[usize::from(numbering.level)];
            let count = &mut counts[instance.definition];
            let number = match (own, *count) {
                (Some(start), _) if !started[index] => start,
                (_, Some(last)) => last + 1,
                _ => level.start,
            };
            started[index] = true;
            *count = Some(number);
            Some(format!("{number} "))
        })
        .collect()
}

fn list_definition() -> ListDefinition {
    ListDefinition {
        id: 1,
        template: None,
        kind: ListKind::Multi,
        name: None,
        levels: (0..9)
            .map(|level| ListLevel {
                start: 1,
                format: NumberFormat::DECIMAL,
                text: vec![LevelText::Level(level), LevelText::Literal(".".to_owned())],
                alignment: LevelAlignment::Left,
                suffix: LevelSuffix::Tab,
                restart_after: None,
                legal: false,
                style: None,
                paragraph: ParaProps::default(),
                run: RunProps::default(),
            })
            .collect(),
    }
}

fn list_overrides() -> Scenario {
    let mut document = Document::default();
    document.numbering.definitions = vec![list_definition()];
    let instance = |start_overrides| ListInstance {
        definition: 0,
        start_overrides,
    };
    document.numbering.instances = vec![instance(vec![]), instance(vec![(0, 5)])];
    let item = |instance| {
        text(
            "item",
            ParaProps {
                numbering: Some(NumberingRef {
                    instance: Some(instance),
                    level: 0,
                }),
                ..ParaProps::default()
            },
            RunProps::default(),
        )
    };
    document.body = vec![item(0), item(0), item(1), item(1)];
    Scenario {
        name: "a list that starts at a number of its own",
        document,
        see: see_numbers,
        expected: "1 2 5 6 ",
        formats: FORMATS,
    }
}

fn see_levels(document: &Document) -> String {
    let lists = &document.numbering;
    paragraphs(document)
        .filter(|paragraph| !words(paragraph).is_empty())
        .map(|paragraph| {
            let level = inherited(document, paragraph, |props, _| props.numbering)
                .and_then(|numbering| {
                    let instance = &lists.instances[numbering.instance?];
                    let levels = &lists.definitions[instance.definition].levels;
                    levels.get(usize::from(numbering.level))
                })
                .filter(|level| !level.text.is_empty());
            let indent = paragraph
                .props
                .indent_left
                .or(level.and_then(|level| level.paragraph.indent_left));
            format!("{} {}; ", words(paragraph), indent.unwrap_or(0))
        })
        .collect()
}

fn list_of_a_style() -> Scenario {
    let mut document = Document::default();
    let mut definition = list_definition();
    definition.levels[0].paragraph.indent_left = Some(720);
    definition.levels[0].legal = true;
    document.numbering.definitions = vec![definition];
    document.numbering.instances = vec![ListInstance {
        definition: 0,
        start_overrides: Vec::new(),
    }];
    let list = |instance| Some(NumberingRef { instance, level: 0 });
    let mut listed = style("Listed", StyleKind::Paragraph);
    listed.paragraph.numbering = list(Some(0));
    document.styles = vec![listed];
    let styled = ParaProps {
        style: Some(0),
        ..ParaProps::default()
    };
    let off = ParaProps {
        numbering: list(None),
        ..styled.clone()
    };
    document.body = vec![
        text("listed", styled, RunProps::default()),
        text("off", off, RunProps::default()),
    ];
    Scenario {
        name: "the list of a style, and switched off",
        document,
        see: see_levels,
        expected: "listed 720; off 0; ",
        formats: FORMATS,
    }
}

fn to(bytes: &[u8], format: FileFormat) -> Vec<u8> {
    convert(bytes, format, &Options::new()).unwrap().output
}

fn read(bytes: &[u8], format: FileFormat) -> Document {
    let converted;
    let docx = if format == FileFormat::Docx {
        bytes
    } else {
        converted = to(bytes, FileFormat::Docx);
        &converted
    };
    litchi_docx::compose::read(&litchi_docx::Package::from_bytes(docx).unwrap())
        .unwrap()
        .0
}

#[test]
fn a_pair_of_formats_shows_the_same() {
    let mut changed = Vec::new();
    for scenario in [
        paragraph_borders(),
        cell_borders(),
        toggles(),
        complex_text(),
        merged_cells("merged cells", false, "false: wide=2 / a=1 b=1 / "),
        merged_cells("a right-to-left table", true, "true: wide=2 / a=1 b=1 / "),
        list_overrides(),
        list_of_a_style(),
    ] {
        let docx = write(&scenario.document)
            .unwrap()
            .package
            .to_bytes()
            .unwrap();
        for &from in scenario.formats {
            let source = if from == FileFormat::Docx {
                docx.clone()
            } else {
                to(&docx, from)
            };
            for &target in scenario.formats {
                let bytes = if target == from {
                    source.clone()
                } else {
                    to(&source, target)
                };
                let seen = (scenario.see)(&read(&bytes, target));
                if seen != scenario.expected {
                    changed.push(format!(
                        "{} from {from:?} to {target:?}: {seen}",
                        scenario.name
                    ));
                }
            }
        }
    }
    assert!(changed.is_empty(), "{}", changed.join("\n"));
}

/// Files hold numbers that no other format takes. They are left out by name,
/// and do not stop the conversion.
#[test]
fn values_out_of_range_do_not_stop_a_conversion() {
    let mut document = Document::default();
    for (indent, lines) in [(31_681, -21), (i32::MIN, i16::MIN), (i32::MAX, i16::MAX)] {
        let props = ParaProps {
            indent_left: Some(indent),
            indent_right: Some(indent),
            indent_first_line: Some(indent),
            space_before: Some(u16::MAX),
            space_before_lines: Some(lines),
            tabs: vec![TabStop {
                position: indent,
                alignment: TabAlignment::Left,
                leader: TabLeader::None,
            }],
            borders: ParagraphBorders {
                top: Some(Border { space: 255, ..LINE }),
                ..ParagraphBorders::default()
            },
            ..ParaProps::default()
        };
        let run = RunProps {
            spacing: Some(lines),
            position: Some(lines),
            kerning: Some(u16::MAX),
            scale: Some(u16::MAX),
            ..RunProps::default()
        };
        document.body.push(text("far", props, run));
        let mut far = cell("cell", 1);
        far.props.margins.top = Some(indent);
        document.body.push(table(
            vec![vec![far, cell("b", 1)]],
            TableProps {
                indent: Some(indent),
                cell_spacing: Some(indent),
                cell_margins: CellMargins {
                    left: Some(indent),
                    ..CellMargins::default()
                },
                ..TableProps::default()
            },
        ));
    }
    let docx = write(&document).unwrap().package.to_bytes().unwrap();
    for target in [FileFormat::Doc, FileFormat::Rtf, FileFormat::Odt] {
        let result = convert(&docx, target, &Options::new());
        assert!(result.is_ok(), "{target:?}: {:?}", result.err());
        let strict = Options::new().on_loss(OnLoss::Fail);
        assert!(convert(&docx, target, &strict).is_err(), "{target:?}");
    }
}

/// Word reads these in one form only, where other readers take several.
#[test]
fn rtf_uses_the_forms_that_word_reads() {
    let rtf = |scenario: Scenario| {
        let docx = write(&scenario.document)
            .unwrap()
            .package
            .to_bytes()
            .unwrap();
        String::from_utf8(to(&docx, FileFormat::Rtf)).unwrap()
    };
    // Word applies a table style twice if both the style and the text state it.
    let toggled = rtf(toggles());
    let (_, sheet) = toggled.split_once("\\stylesheet").unwrap();
    let (sheet, _) = sheet.split_once("Bold;").unwrap();
    assert!(!sheet.contains("\\b1"), "{sheet}");
    // The controls of the run itself are those of the complex text.
    let complex = rtf(complex_text());
    let (_, own) = complex.split_once("\\rtlch\\fcs0").unwrap();
    let (own, _) = own.split_once(' ').unwrap();
    assert!(own.contains("\\b1") && own.contains("\\fs44"), "{own}");
    let table = rtf(merged_cells("", true, ""));
    assert!(table.contains("\\rtlrow"));
    let of_word = read(table.replace("\\taprtl", "").as_bytes(), FileFormat::Rtf);
    assert_eq!(see_cells(&of_word), "true: wide=2 / a=1 b=1 / ");
    let lists = rtf(list_overrides());
    assert!(!lists.contains("\\listoverrideformat"));
    assert!(
        lists
            .contains("\\listoverridecount1{\\lfolevel\\listoverridestartat\\levelstartat5}\\ls2}")
    );
    assert!(rtf(list_of_a_style()).contains("\\levellegal1"));
    let borders = rtf(cell_borders());
    assert!(borders.contains("\\clbrdrt\\brdrnone"));
}

/// A paragraph of RTF without a style has the style Normal, and states its
/// own lines all the same.
#[test]
fn an_rtf_paragraph_without_lines_has_none_of_its_style() {
    let rtf = r"{\rtf1{\stylesheet{\brdrt\brdrs\brdrw20 \brdrb\brdrs\brdrw20 Normal;}}\pard\brdrt\brdrs\brdrw20 \brdrb\brdrs\brdrw20 framed\par\pard plain\par}";
    let document = read(rtf.as_bytes(), FileFormat::Rtf);
    assert_eq!(
        see_paragraph_borders(&document),
        "framed true true; plain false false; "
    );
}

/// Word keeps the line of the style unless its padding goes as well.
#[test]
fn odt_switches_a_line_off_with_its_padding() {
    let docx = write(&paragraph_borders().document)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let odt = to(&docx, FileFormat::Odt);
    let package = litchi_odf_common::core::OwnedPackage::from_bytes(odt).unwrap();
    let content = String::from_utf8(package.get_file("content.xml").unwrap()).unwrap();
    assert!(
        content.contains(r#"fo:border-top="none" fo:padding-top="0pt""#),
        "{content}"
    );
}

/// Text without a size has 10 points in Word, but 12 in RTF.
#[test]
fn rtf_states_the_size_of_text_without_one() {
    let sizes = |default: Option<u16>| {
        let mut document = Document::default();
        document.defaults.run.size = default;
        let complex = RunProps {
            right_to_left: Some(true),
            ..RunProps::default()
        };
        document.body = vec![
            text("latin", ParaProps::default(), RunProps::default()),
            text("complex", ParaProps::default(), complex),
        ];
        let docx = write(&document).unwrap().package.to_bytes().unwrap();
        let rtf = to(&docx, FileFormat::Rtf);
        let mut sizes = Vec::new();
        for part in String::from_utf8(rtf).unwrap().split("\\fs").skip(1) {
            sizes.push(part.chars().take(2).collect::<String>());
        }
        sizes.dedup();
        sizes
    };
    assert_eq!(sizes(None), ["20"]);
    assert_eq!(sizes(Some(24)).first().unwrap(), "24");
}

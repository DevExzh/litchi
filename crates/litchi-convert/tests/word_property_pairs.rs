//! Every formatting property of the word-processing model, through every pair
//! of formats: the value must come back, or the report must name the property.
#![cfg(all(feature = "word", feature = "odt", feature = "rtf"))]

use litchi_convert::{FileFormat, Options, Reason, Report, convert};
use litchi_core::RGBColor;
use litchi_docx::compose::*;

const FORMATS: [FileFormat; 4] = [
    FileFormat::Docx,
    FileFormat::Doc,
    FileFormat::Rtf,
    FileFormat::Odt,
];

/// One property: how to set it, and how to read its value back.
struct Property {
    name: &'static str,
    set: fn(&mut Document),
    get: fn(&Document) -> String,
}

fn paragraph(document: &mut Document) -> &mut Paragraph {
    document
        .body
        .iter_mut()
        .find_map(|block| match block {
            Block::Paragraph(paragraph) => Some(paragraph),
            Block::Table(_) => None,
        })
        .expect("a paragraph")
}

fn run(document: &mut Document) -> &mut RunProps {
    paragraph(document)
        .inlines
        .iter_mut()
        .find_map(|inline| match inline {
            Inline::Text { props, .. } => Some(props),
            _ => None,
        })
        .expect("a run")
}

fn table(document: &mut Document) -> &mut Table {
    document
        .body
        .iter_mut()
        .find_map(|block| match block {
            Block::Table(table) => Some(table),
            Block::Paragraph(_) => None,
        })
        .expect("a table")
}

fn section(document: &mut Document) -> &mut SectionProps {
    &mut document.sections.first_mut().expect("a section").props
}

macro_rules! property {
    ($name:literal, $part:ident($($field:ident).+) = $value:expr) => {
        Property {
            name: $name,
            set: |document| $part(document).$($field).+ = $value,
            get: |document| format!("{:?}", $part(&mut document.clone()).$($field).+),
        }
    };
}

const RED: RGBColor = RGBColor::new(200, 30, 30);
const BLUE: RGBColor = RGBColor::new(20, 40, 160);

const fn border(style: BorderStyle, width: u8, space: u8) -> Border {
    Border {
        style,
        width,
        space,
        color: Some(RED),
        shadow: false,
    }
}

const FILL: Shading = Shading {
    color: None,
    fill: Some(RED),
    pattern: ShadingPattern(0),
};

/// A quarter of the area in blue on red.
const PATTERN: Shading = Shading {
    color: Some(BLUE),
    fill: Some(RED),
    pattern: ShadingPattern(5),
};

fn run_properties() -> Vec<Property> {
    vec![
        property!("bold", run(bold) = Some(true)),
        property!("italic", run(italic) = Some(true)),
        property!("complex script bold", run(bold_cs) = Some(true)),
        property!("complex script italic", run(italic_cs) = Some(true)),
        property!("complex script size", run(size_cs) = Some(30)),
        property!("underline", run(underline) = Some(Underline::Single)),
        property!(
            "underline style",
            run(underline) = Some(Underline::DashDotHeavy)
        ),
        property!(
            "underline style",
            run(underline) = Some(Underline::DashLong)
        ),
        property!(
            "underline style",
            run(underline) = Some(Underline::WavyDouble)
        ),
        Property {
            name: "underline color",
            set: |document| {
                run(document).underline = Some(Underline::Single);
                run(document).underline_color = Some(RED);
            },
            get: |document| format!("{:?}", run(&mut document.clone()).underline_color),
        },
        property!("strikethrough", run(strike) = Some(true)),
        property!("double strikethrough", run(double_strike) = Some(true)),
        property!("all caps", run(caps) = Some(true)),
        property!("small caps", run(small_caps) = Some(true)),
        property!("hidden text", run(hidden) = Some(true)),
        property!("outline", run(outline) = Some(true)),
        property!("shadow", run(shadow) = Some(true)),
        property!("emboss", run(emboss) = Some(true)),
        property!("engrave", run(imprint) = Some(true)),
        property!("no proofing", run(no_proof) = Some(true)),
        property!(
            "superscript",
            run(vertical) = Some(VerticalAlign::Superscript)
        ),
        property!("subscript", run(vertical) = Some(VerticalAlign::Subscript)),
        property!("baseline offset", run(position) = Some(6)),
        property!("font size", run(size) = Some(31)),
        property!("font", run(fonts.ascii) = Some("Arial".into())),
        property!(
            "East Asian font",
            run(fonts.east_asia) = Some("SimSun".into())
        ),
        property!(
            "complex script font",
            run(fonts.complex_script) = Some("Courier New".into())
        ),
        property!("font hint", run(fonts.hint) = Some(FontHint::EastAsia)),
        property!("text color", run(color) = Some(Some(RED))),
        property!("highlight", run(highlight) = Some(Highlight::DarkCyan)),
        property!("text shading", run(shading) = Some(FILL)),
        property!("text shading pattern", run(shading) = Some(PATTERN)),
        property!(
            "text border",
            run(border) = Some(border(BorderStyle::Single, 8, 0))
        ),
        property!("character spacing", run(spacing) = Some(30)),
        property!("kerning", run(kerning) = Some(24)),
        property!("character scale", run(scale) = Some(150)),
        property!("language", run(language.latin) = Some(0x0407)),
        property!(
            "East Asian language",
            run(language.east_asia) = Some(0x0411)
        ),
        property!("complex script language", run(language.bidi) = Some(0x0401)),
        property!("right-to-left text", run(right_to_left) = Some(true)),
        property!("complex script text", run(complex_script) = Some(true)),
        property!("emphasis mark", run(emphasis) = Some(Emphasis::Dot)),
        property!("special hidden text", run(special_vanish) = Some(true)),
    ]
}

macro_rules! para {
    ($name:literal, $($field:ident).+ = $value:expr) => {
        property!($name, paragraph(props.$($field).+) = $value)
    };
}

fn paragraph_properties() -> Vec<Property> {
    vec![
        para!("alignment", alignment = Some(Alignment::Right)),
        para!("alignment", alignment = Some(Alignment::Justify)),
        para!("alignment", alignment = Some(Alignment::Distribute)),
        para!("alignment", alignment = Some(Alignment::JustifyMedium)),
        para!("left indent", indent_left = Some(700)),
        para!("right indent", indent_right = Some(500)),
        para!("first line indent", indent_first_line = Some(-300)),
        para!("left indent in characters", indent_left_chars = Some(200)),
        para!("right indent in characters", indent_right_chars = Some(100)),
        para!(
            "first line indent in characters",
            indent_first_line_chars = Some(200)
        ),
        para!("space before", space_before = Some(240)),
        para!("space after", space_after = Some(120)),
        para!("space before in lines", space_before_lines = Some(100)),
        para!("space after in lines", space_after_lines = Some(50)),
        para!("automatic space before", space_before_auto = Some(true)),
        para!("automatic space after", space_after_auto = Some(true)),
        para!("line spacing", line_spacing = Some(LineSpacing::Auto(360))),
        para!("line spacing", line_spacing = Some(LineSpacing::Exact(300))),
        para!(
            "line spacing",
            line_spacing = Some(LineSpacing::AtLeast(300))
        ),
        para!("keep with next", keep_next = Some(true)),
        para!("keep lines together", keep_lines = Some(true)),
        para!("page break before", page_break_before = Some(true)),
        Property {
            name: "widow control",
            set: |document| paragraph(document).props.widow_control = Some(false),
            // RTF and ODT state it for the whole document.
            get: |document| {
                let own = paragraph(&mut document.clone()).props.widow_control;
                format!("{:?}", own.or(document.defaults.paragraph.widow_control))
            },
        },
        para!("contextual spacing", contextual_spacing = Some(true)),
        para!("no line numbers", suppress_line_numbers = Some(true)),
        para!("no hyphenation", suppress_auto_hyphens = Some(true)),
        para!("mirrored indents", mirror_indents = Some(true)),
        para!("right-to-left paragraph", bidi = Some(true)),
        para!("line breaking rules", kinsoku = Some(false)),
        para!("word wrap", word_wrap = Some(false)),
        para!("hanging punctuation", overflow_punctuation = Some(false)),
        para!("compressed punctuation", top_line_punctuation = Some(true)),
        para!(
            "space between Asian and Latin text",
            auto_space_east_asian_latin = Some(false)
        ),
        para!(
            "space between Asian text and numbers",
            auto_space_east_asian_numbers = Some(false)
        ),
        para!("outline level", outline_level = Some(3)),
        para!(
            "tab stops",
            tabs = vec![TabStop {
                position: 3000,
                alignment: TabAlignment::Decimal,
                leader: TabLeader::Dot,
            }]
        ),
        para!(
            "paragraph borders",
            borders.top = Some(border(BorderStyle::Double, 6, 4))
        ),
        para!(
            "paragraph border between",
            borders.between = Some(border(BorderStyle::Single, 8, 1))
        ),
        para!(
            "paragraph border bar",
            borders.bar = Some(border(BorderStyle::Single, 8, 1))
        ),
        para!("paragraph shading", shading = Some(FILL)),
        para!("paragraph shading pattern", shading = Some(PATTERN)),
    ]
}

fn table_properties() -> Vec<Property> {
    vec![
        property!("table width", table(props.width) = Some(Width::Twips(5000))),
        property!(
            "table width",
            table(props.width) = Some(Width::Percent(2500))
        ),
        property!(
            "table alignment",
            table(props.alignment) = Some(TableAlignment::Center)
        ),
        property!("table indent", table(props.indent) = Some(400)),
        property!("table cell spacing", table(props.cell_spacing) = Some(60)),
        property!("fixed table layout", table(props.fixed_layout) = true),
        property!("right-to-left table", table(props.bidi_visual) = true),
        Property {
            name: "table borders",
            set: |document| {
                table(document).props.borders = TableBorders {
                    top: Some(border(BorderStyle::Double, 6, 0)),
                    left: Some(border(BorderStyle::Single, 8, 0)),
                    bottom: Some(border(BorderStyle::Single, 12, 0)),
                    right: Some(border(BorderStyle::Dotted, 8, 0)),
                    inside_horizontal: Some(border(BorderStyle::Dashed, 4, 0)),
                    inside_vertical: Some(border(BorderStyle::Single, 4, 0)),
                }
            },
            get: |document| effective_borders(&mut document.clone()),
        },
        Property {
            name: "table margins",
            set: |document| {
                table(document).props.cell_margins = CellMargins {
                    top: Some(20),
                    left: Some(140),
                    bottom: Some(40),
                    right: Some(160),
                }
            },
            get: |document| {
                let table = table(&mut document.clone()).clone();
                let (own, all) = (
                    table.rows[1].cells[1].props.margins,
                    table.props.cell_margins,
                );
                format!(
                    "{:?}",
                    [
                        own.top.or(all.top),
                        own.left.or(all.left),
                        own.bottom.or(all.bottom),
                        own.right.or(all.right),
                    ]
                )
            },
        },
        Property {
            name: "table shading",
            set: |document| table(document).props.shading = Some(FILL),
            get: |document| {
                let table = table(&mut document.clone()).clone();
                format!(
                    "{:?}",
                    table.rows[1].cells[1].props.shading.or(table.props.shading)
                )
            },
        },
        property!(
            "row height",
            row(props.height) = Some(RowHeight::AtLeast(600))
        ),
        property!(
            "row height",
            row(props.height) = Some(RowHeight::Exact(600))
        ),
        property!("heading row", row(props.header) = true),
        property!("unbroken row", row(props.cant_split) = true),
        property!(
            "cell borders",
            cell(props.borders.top) = Some(border(BorderStyle::Triple, 6, 0))
        ),
        property!("cell shading", cell(props.shading) = Some(FILL)),
        property!("cell shading pattern", cell(props.shading) = Some(PATTERN)),
        property!(
            "cell vertical alignment",
            cell(props.vertical_align) = Some(CellVerticalAlign::Center)
        ),
        property!("cell margins", cell(props.margins.top) = Some(80)),
        property!("cell margins", cell(props.margins.left) = Some(90)),
        property!("cell no wrap", cell(props.no_wrap) = true),
        property!("cell fit text", cell(props.fit_text) = true),
        property!(
            "cell text direction",
            cell(props.text_direction) = Some(CellTextDirection::BottomToTopLeftToRight)
        ),
        property!(
            "cell text direction",
            cell(props.text_direction) = Some(CellTextDirection::TopToBottomRightToLeft)
        ),
    ]
}

fn row(document: &mut Document) -> &mut Row {
    &mut table(document).rows[0]
}

fn cell(document: &mut Document) -> &mut Cell {
    &mut row(document).cells[0]
}

/// The lines around the first cell and those of the last one: its own, or
/// those of the table.
fn effective_borders(document: &mut Document) -> String {
    let table = table(document);
    let own = |row: usize, column: usize| table.rows[row].cells[column].props.borders;
    let all = table.props.borders;
    let lines = [
        own(0, 0).top.or(all.top),
        own(0, 0).left.or(all.left),
        own(0, 0).bottom.or(all.inside_horizontal),
        own(0, 0).right.or(all.inside_vertical),
        own(1, 1).top.or(all.inside_horizontal),
        own(1, 1).left.or(all.inside_vertical),
        own(1, 1).bottom.or(all.bottom),
        own(1, 1).right.or(all.right),
    ];
    format!("{lines:?}")
}

fn section_properties() -> Vec<Property> {
    vec![
        property!("page size", section(page_width) = 11_906),
        property!("landscape", section(landscape) = true),
        property!("page margins", section(margin_left) = 1000),
        property!("page gutter", section(gutter) = 300),
        Property {
            name: "header distance",
            set: |document| {
                let section = document.sections.first_mut().expect("a section");
                section.props.header_distance = 500;
                section.headers.default = Some(vec![Block::Paragraph(text("Header"))]);
            },
            get: |document| format!("{:?}", section(&mut document.clone()).header_distance),
        },
        property!("columns", section(columns.count) = 2),
        Property {
            name: "column separator",
            set: |document| {
                section(document).columns.count = 2;
                section(document).columns.separator = true;
            },
            get: |document| format!("{:?}", section(&mut document.clone()).columns.separator),
        },
        property!(
            "vertical page alignment",
            section(vertical_align) = SectionVerticalAlign::Center
        ),
        property!("right-to-left section", section(right_to_left) = true),
        property!("first page number", section(page_number_start) = Some(5)),
        property!(
            "page number format",
            section(page_number_format) = Some(NumberFormat(2))
        ),
        property!(
            "line numbering",
            section(line_numbering) = Some(LineNumbering {
                count_by: 5,
                start: 1,
                distance: 300,
                restart: LineNumberRestart::EachPage,
            })
        ),
        property!(
            "section text direction",
            section(text_direction) = Some(CellTextDirection::TopToBottomRightToLeft)
        ),
        Property {
            name: "document grid",
            set: |document| {
                section(document).document_grid = DocumentGrid::Lines;
                section(document).line_pitch = Some(312);
            },
            get: |document| {
                let mut document = document.clone();
                let props = section(&mut document);
                format!("{:?} {:?}", props.document_grid, props.line_pitch)
            },
        },
    ]
}

fn text(text: &str) -> Paragraph {
    Paragraph {
        inlines: vec![Inline::Text {
            text: text.to_owned(),
            props: RunProps::default(),
        }],
        ..Paragraph::default()
    }
}

/// A paragraph, a table of two by two cells, and a paragraph.
fn plain() -> Document {
    let mut document = Document::default();
    let cell = |name: &str| Cell {
        props: CellProps {
            grid_span: 1,
            width: Some(2000),
            ..CellProps::default()
        },
        blocks: vec![Block::Paragraph(text(name))],
    };
    document.body = vec![
        Block::Paragraph(text("Some text")),
        Block::Table(Table {
            grid: vec![2000, 2000],
            rows: vec![
                Row {
                    cells: vec![cell("a"), cell("b")],
                    ..Row::default()
                },
                Row {
                    cells: vec![cell("c"), cell("d")],
                    ..Row::default()
                },
            ],
            ..Table::default()
        }),
        Block::Paragraph(text("End")),
    ];
    document.sections = vec![Section {
        end: document.body.len(),
        props: SectionProps::default(),
        headers: HeaderFooterSet::default(),
        footers: HeaderFooterSet::default(),
    }];
    document
}

fn read(bytes: &[u8], format: FileFormat) -> Document {
    let converted;
    let docx = if format == FileFormat::Docx {
        bytes
    } else {
        converted = to(bytes, FileFormat::Docx).0;
        &converted
    };
    litchi_docx::compose::read(&litchi_docx::Package::from_bytes(docx).unwrap())
        .unwrap()
        .0
}

fn to(bytes: &[u8], format: FileFormat) -> (Vec<u8>, Report) {
    let converted = convert(bytes, format, &Options::new()).unwrap();
    (converted.output, converted.report)
}

fn names(report: &Report, property: &str) -> bool {
    report.findings().iter().any(|finding| {
        matches!(&finding.reason, Reason::FormattingProperty { name, .. } if *name == property)
    })
}

#[test]
fn a_pair_of_formats_keeps_or_reports_every_property() {
    let mut lost = Vec::new();
    for property in run_properties()
        .into_iter()
        .chain(paragraph_properties())
        .chain(table_properties())
        .chain(section_properties())
    {
        let mut document = plain();
        (property.set)(&mut document);
        let docx = write(&document).unwrap().package.to_bytes().unwrap();
        let plain = (property.get)(&plain());
        for from in FORMATS {
            let source = if from == FileFormat::Docx {
                docx.clone()
            } else {
                to(&docx, from).0
            };
            let value = (property.get)(&read(&source, from));
            // This source does not hold the property.
            if value == plain || value == "None" {
                continue;
            }
            for target in FORMATS.into_iter().filter(|target| *target != from) {
                let (bytes, report) = to(&source, target);
                let result = (property.get)(&read(&bytes, target));
                // Litchi's RTF model cannot tell this switch from its absence.
                let unreadable = property.name == "no hyphenation"
                    && target == FileFormat::Rtf
                    && bytes.windows(9).any(|word| word == br"\hyphpar0");
                // Tables of ODT have a fixed layout in every program.
                let implied = property.name == "fixed table layout" && target == FileFormat::Odt;
                if implied {
                    assert!(!names(&report, property.name));
                }
                let state = if result == value || unreadable || implied {
                    "kept"
                } else if names(&report, property.name) {
                    "reported"
                } else {
                    "LOST"
                };
                if state == "LOST" {
                    lost.push(format!(
                        "{} from {from:?} to {target:?}: {value} became {result}",
                        property.name
                    ));
                }
            }
        }
    }
    assert!(lost.is_empty(), "{}", lost.join("\n"));
}

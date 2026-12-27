//! Formatting that a DOCX file states in its table and list styles, which
//! the other text formats hold on the text itself.
#![cfg(all(feature = "word", feature = "odt", feature = "rtf"))]

use litchi_convert::{FileFormat, Options, Reason, convert};
use litchi_docx::compose::{
    self, Block, Cell, CellProps, Document, Inline, LevelAlignment, LevelSuffix, LevelText,
    ListDefinition, ListInstance, ListKind, ListLevel, NumberFormat, NumberingRef, ParaProps,
    Paragraph, Row, RunProps, Style, StyleKind, Table, TableProps,
};

const TARGETS: [FileFormat; 3] = [FileFormat::Doc, FileFormat::Rtf, FileFormat::Odt];

fn text(text: &str, props: ParaProps) -> Block {
    Block::Paragraph(Paragraph {
        props,
        inlines: vec![Inline::Text {
            text: text.to_owned(),
            props: RunProps::default(),
        }],
        ..Paragraph::default()
    })
}

/// The DOCX bytes of `document` with one replacement in one of its parts.
fn docx(document: &Document, part: &str, from: &str, to: &str) -> Vec<u8> {
    let bytes = compose::write(document)
        .unwrap()
        .package
        .to_bytes()
        .unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new(part).unwrap();
    let xml = String::from_utf8(package.get_part(&uri).unwrap().blob().to_vec()).unwrap();
    assert!(xml.contains(from), "{xml}");
    package
        .replace_part_payloads(vec![(uri, xml.replacen(from, to, 1).into_bytes())])
        .unwrap();
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    output
}

fn read(bytes: &[u8]) -> Document {
    let docx = convert(bytes, FileFormat::Docx, &Options::new())
        .unwrap()
        .output;
    compose::read(&litchi_docx::Package::from_bytes(&docx).unwrap())
        .unwrap()
        .0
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

#[test]
fn cells_take_the_text_formatting_of_their_table_style() {
    let mut document = Document::default();
    document.defaults.paragraph.space_after = Some(160);
    document.styles = vec![
        Style {
            paragraph: ParaProps {
                space_after: Some(0),
                indent_left: Some(300),
                ..ParaProps::default()
            },
            run: RunProps {
                bold: Some(true),
                ..RunProps::default()
            },
            table: Some(TableProps::default()),
            ..style("Grid", StyleKind::Table)
        },
        Style {
            paragraph: ParaProps {
                space_after: Some(80),
                ..ParaProps::default()
            },
            ..style("Spaced", StyleKind::Paragraph)
        },
    ];
    let cell = |block| Cell {
        props: CellProps {
            grid_span: 1,
            width: Some(2000),
            ..CellProps::default()
        },
        blocks: vec![block],
    };
    let styled = ParaProps {
        style: Some(1),
        ..ParaProps::default()
    };
    document.body = vec![
        Block::Table(Table {
            props: TableProps {
                style: Some(0),
                ..TableProps::default()
            },
            grid: vec![2000, 2000],
            rows: vec![Row {
                cells: vec![
                    cell(text("plain", ParaProps::default())),
                    cell(text("styled", styled)),
                ],
                ..Row::default()
            }],
        }),
        text("after", ParaProps::default()),
    ];
    let source = docx(
        &document,
        "/word/styles.xml",
        "</w:style>",
        r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:i/></w:rPr></w:tblStylePr></w:style>"#,
    );
    for target in TARGETS {
        let converted = convert(&source, target, &Options::new()).unwrap();
        let lost = Reason::FormattingProperty {
            name: "table style row and column formatting",
            count: 1,
        };
        assert!(
            converted
                .report
                .findings()
                .iter()
                .any(|finding| finding.reason == lost),
            "{target:?}"
        );
        if target == FileFormat::Rtf {
            // The RTF reader keeps only the alignment of text in cells.
            let rtf = String::from_utf8(converted.output).unwrap();
            for (text, spacing) in [("plain", "\\sa0"), ("styled", "\\sa80")] {
                let (before, _) = rtf.split_once(&format!(" {text}")).unwrap();
                let (_, controls) = before.rsplit_once("\\pard").unwrap();
                for control in ["\\li300", spacing, "\\b1"] {
                    assert!(controls.contains(control), "{controls}");
                }
            }
            continue;
        }
        let result = read(&converted.output);
        let Some(Block::Table(table)) = result.body.first() else {
            panic!("{target:?}: a table");
        };
        for (cell, after) in table.rows[0].cells.iter().zip([0, 80]) {
            let Block::Paragraph(paragraph) = &cell.blocks[0] else {
                panic!("{target:?}: a paragraph");
            };
            let mut props = paragraph.props.clone();
            if let Some(style) = props.style.map(|index| &result.styles[index]) {
                props.space_after = props.space_after.or(style.paragraph.space_after);
            }
            let spacing = props
                .space_after
                .or(result.defaults.paragraph.space_after)
                .unwrap_or(0);
            assert_eq!(spacing, after, "{target:?}");
            assert_eq!(props.indent_left, Some(300), "{target:?}");
            let Some(run) = paragraph.inlines[0].run_properties() else {
                panic!("{target:?}: a run");
            };
            assert_eq!(run.bold, Some(true), "{target:?}");
        }
    }
}

fn list(format: NumberFormat) -> ListDefinition {
    ListDefinition {
        id: 1,
        template: None,
        kind: ListKind::Multi,
        name: None,
        levels: vec![ListLevel {
            start: 1,
            format,
            text: vec![LevelText::Level(0), LevelText::Literal(".".to_owned())],
            alignment: LevelAlignment::Left,
            suffix: LevelSuffix::Tab,
            restart_after: None,
            legal: false,
            style: None,
            paragraph: ParaProps::default(),
            run: RunProps::default(),
        }],
    }
}

fn list_document() -> Document {
    let mut document = Document::default();
    document.numbering.definitions = vec![list(NumberFormat::DECIMAL)];
    document.numbering.instances = vec![ListInstance {
        definition: 0,
        start_overrides: Vec::new(),
    }];
    let numbering = Some(NumberingRef {
        instance: Some(0),
        level: 0,
    });
    document.body = vec![text(
        "item",
        ParaProps {
            numbering,
            ..ParaProps::default()
        },
    )];
    document
}

fn level_format(document: &Document) -> Option<NumberFormat> {
    let Block::Paragraph(paragraph) = &document.body[0] else {
        return None;
    };
    let numbering = paragraph.props.numbering?;
    let instance = document.numbering.instances.get(numbering.instance?)?;
    let definition = &document.numbering.definitions[instance.definition];
    Some(definition.levels.get(usize::from(numbering.level))?.format)
}

#[test]
fn a_list_keeps_levels_of_its_own_and_those_of_a_linked_style() {
    const LEVEL: &str = r#"<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerRoman"/><w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/></w:lvl>"#;
    let document = list_document();
    let own = docx(
        &document,
        "/word/numbering.xml",
        "</w:num>",
        &format!(r#"<w:lvlOverride w:ilvl="0">{LEVEL}</w:lvlOverride></w:num>"#),
    );
    let linked = docx(
        &document,
        "/word/numbering.xml",
        "<w:abstractNum ",
        &format!(
            r#"<w:abstractNum w:abstractNumId="77"><w:styleLink w:val="Outline"/>{LEVEL}</w:abstractNum><w:abstractNum w:abstractNumId="78"><w:numStyleLink w:val="Outline"/></w:abstractNum><w:abstractNum "#
        ),
    );
    // Point the list at the definition without levels.
    let mut package = litchi_opc::OpcPackage::from_bytes(&linked, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/word/numbering.xml").unwrap();
    let xml = String::from_utf8(package.get_part(&uri).unwrap().blob().to_vec()).unwrap();
    let at = xml.find("<w:num ").unwrap();
    let (head, tail) = xml.split_at(at);
    let start = tail.find("<w:abstractNumId w:val=\"").unwrap() + 24;
    let end = start + tail[start..].find('"').unwrap();
    let xml = format!("{head}{}78{}", &tail[..start], &tail[end..]);
    package
        .replace_part_payloads(vec![(uri, xml.into_bytes())])
        .unwrap();
    let mut linked = Vec::new();
    package.write_to(&mut linked).unwrap();
    for source in [own, linked] {
        for target in TARGETS {
            let converted = convert(&source, target, &Options::new()).unwrap();
            assert_eq!(
                level_format(&read(&converted.output)),
                Some(NumberFormat(2)),
                "{target:?}"
            );
        }
    }
}

fn default_table() -> Document {
    Document {
        styles: vec![Style {
            is_default: true,
            table: Some(TableProps::default()),
            ..style("Grid", StyleKind::Table)
        }],
        body: vec![Block::Table(Table {
            grid: vec![2000],
            rows: vec![Row {
                cells: vec![Cell {
                    blocks: vec![text("A", ParaProps::default())],
                    props: CellProps {
                        grid_span: 1,
                        ..Default::default()
                    },
                }],
                ..Default::default()
            }],
            ..Default::default()
        })],
        ..Default::default()
    }
}

#[test]
fn table_properties_outside_the_cells_report_their_loss() {
    let document = default_table();
    let row = |properties: &str| {
        docx(
            &document,
            "/word/document.xml",
            "<w:tr>",
            &format!("<w:tr>{properties}"),
        )
    };
    let styled = |content: &str| {
        docx(
            &document,
            "/word/styles.xml",
            "</w:style>",
            &format!("{content}</w:style>"),
        )
    };
    for (source, name, count) in [
        (
            styled(r#"<w:tcPr><w:shd w:val="clear" w:fill="FFF2CC"/></w:tcPr>"#),
            "table style cell and row formatting",
            1,
        ),
        (
            styled(r#"<w:tcPr><w:tcBorders><w:top w:val="nil"/></w:tcBorders></w:tcPr>"#),
            "table style cell and row formatting",
            0,
        ),
        (
            styled(
                r#"<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="FFF2CC"/></w:tcPr></w:tblStylePr>"#,
            ),
            "table style row and column formatting",
            1,
        ),
        (
            row(r#"<w:trPr><w:jc w:val="center"/></w:trPr>"#),
            "row alignment",
            1,
        ),
        (
            row(
                r#"<w:tblPrEx><w:tblBorders><w:top w:val="single" w:sz="8"/></w:tblBorders></w:tblPrEx>"#,
            ),
            "row table borders",
            1,
        ),
        (
            row(r#"<w:trPr><w:jc w:val="left"/></w:trPr>"#),
            "row alignment",
            0,
        ),
        (
            row(r#"<w:tblPrEx><w:tblBorders/></w:tblPrEx>"#),
            "row table borders",
            0,
        ),
    ] {
        for target in TARGETS {
            let result = convert(&source, target, &Options::new()).unwrap();
            let lost = Reason::FormattingProperty { name, count: 1 };
            assert_eq!(
                result
                    .report
                    .findings()
                    .iter()
                    .filter(|f| f.reason == lost)
                    .count(),
                count,
                "{target:?} {name}"
            );
        }
    }
}

#[test]
fn rtf_paragraph_styles_state_the_size_new_text_inherits() {
    let mut doc = Document::default();
    doc.defaults.run.size = Some(22);
    doc.styles = vec![
        Style {
            is_default: true,
            ..style("Normal", StyleKind::Paragraph)
        },
        Style {
            run: RunProps {
                size: Some(36),
                ..Default::default()
            },
            ..style("Large", StyleKind::Paragraph)
        },
        Style {
            based_on: Some(1),
            ..style("Child", StyleKind::Paragraph)
        },
    ];
    doc.body.push(text("body", ParaProps::default()));
    let source = compose::write(&doc).unwrap().package.to_bytes().unwrap();
    let rtf = String::from_utf8(
        convert(&source, FileFormat::Rtf, &Options::new())
            .unwrap()
            .output,
    )
    .unwrap();
    for (name, size) in [("Normal", 22), ("Large", 36), ("Child", 36)] {
        let (before, _) = rtf.split_once(&format!(" {name};")).unwrap();
        let (_, style) = before.rsplit_once('{').unwrap();
        assert!(style.contains(&format!("\\fs{size}")), "{name}: {style}");
    }
}

#[test]
fn row_line_hidden_by_a_cell_border_is_not_lost() {
    let mut doc = default_table();
    let Block::Table(t) = &mut doc.body[0] else {
        unreachable!()
    };
    t.rows[0].cells[0].props.borders.top = Some(compose::Border {
        style: compose::BorderStyle::Single,
        width: 8,
        space: 0,
        color: Some(litchi_core::RGBColor::new(255, 0, 0)),
        shadow: false,
    });
    for color in ["FF0000", "0000FF"] {
        let xml = format!(
            r#"<w:tr><w:tblPrEx><w:tblBorders><w:top w:val="single" w:sz="8" w:color="{color}"/></w:tblBorders></w:tblPrEx>"#
        );
        let input = docx(&doc, "/word/document.xml", "<w:tr>", &xml);
        for target in TARGETS {
            let result = convert(&input, target, &Options::new()).unwrap();
            assert!(
                !result.report.findings().iter().any(|f| matches!(
                    f.reason,
                    Reason::FormattingProperty {
                        name: "row table borders",
                        ..
                    }
                )),
                "{target:?}: {color}"
            );
        }
    }
}

#[test]
fn only_visible_default_table_style_losses_are_reported() {
    use litchi_docx::compose::{Border, BorderStyle, Shading, ShadingPattern};
    let mut doc = default_table();
    let Block::Table(t) = &mut doc.body[0] else {
        unreachable!()
    };
    t.rows[0].cells[0].props.shading = Some(Shading {
        fill: Some(litchi_core::RGBColor::new(0, 0, 255)),
        color: None,
        pattern: ShadingPattern(0),
    });
    t.props.borders.top = Some(Border {
        style: BorderStyle::Single,
        width: 8,
        space: 0,
        color: Some(litchi_core::RGBColor::new(255, 0, 0)),
        shadow: false,
    });
    for named in [false, true] {
        let Block::Table(t) = &mut doc.body[0] else {
            unreachable!()
        };
        t.props.style = named.then_some(0);
        for (change, lost) in [
            (r#"<w:tcPr><w:vAlign w:val="bottom"/></w:tcPr>"#, true),
            (r#"<w:tcPr><w:vAlign w:val="top"/></w:tcPr>"#, false),
            (
                r#"<w:tcPr><w:shd w:val="clear" w:fill="0000FF"/></w:tcPr>"#,
                false,
            ),
            (
                r#"<w:tcPr><w:shd w:val="clear" w:fill="FFF2CC"/></w:tcPr>"#,
                false,
            ),
            (
                r#"<w:tcPr><w:tcBorders><w:bottom w:val="nil"/></w:tcBorders></w:tcPr>"#,
                false,
            ),
            (
                r#"<w:tcPr><w:tcBorders><w:top w:val="nil"/></w:tcBorders></w:tcPr>"#,
                true,
            ),
            (r#"<w:tblStylePr w:type="firstRow"/>"#, false),
            (
                r#"<w:tblStylePr w:type="firstRow"><w:tcPr><w:shd w:val="clear" w:fill="AA0000"/></w:tcPr></w:tblStylePr>"#,
                false,
            ),
        ] {
            let input = docx(
                &doc,
                "/word/styles.xml",
                "</w:style>",
                &format!("{change}</w:style>"),
            );
            for target in TARGETS {
                let result = convert(&input, target, &Options::new()).unwrap();
                let found = result.report.findings().iter().any(|f| {
                    matches!(
                        f.reason,
                        Reason::FormattingProperty {
                            name: "table style cell and row formatting"
                                | "table style row and column formatting",
                            ..
                        }
                    )
                });
                assert_eq!(found, lost, "{target:?} {change}");
            }
        }
    }
}

#[test]
fn a_custom_note_mark_replaced_by_a_number_is_reported() {
    use litchi_docx::compose::{Note, NoteKind};
    let document = Document {
        body: vec![Block::Paragraph(Paragraph {
            inlines: vec![Inline::NoteReference {
                kind: NoteKind::Footnote,
                index: 0,
                props: RunProps::default(),
            }],
            ..Default::default()
        })],
        footnotes: vec![Note {
            blocks: vec![text("*custom", ParaProps::default())],
        }],
        ..Default::default()
    };
    let bytes = docx(
        &document,
        "/word/document.xml",
        "<w:footnoteReference ",
        r#"<w:footnoteReference w:customMarkFollows="1" "#,
    );
    for target in TARGETS {
        let converted = convert(&bytes, target, &Options::new()).unwrap();
        assert!(
            converted.report.findings().iter().any(|f| f.reason
                == Reason::FormattingProperty {
                    name: "custom note mark",
                    count: 1
                }),
            "{target:?}"
        );
    }
}

#[test]
fn default_style_checks_keep_uncompared_and_inherited_losses() {
    let mut doc = default_table();
    let Block::Table(t) = &mut doc.body[0] else {
        unreachable!()
    };
    t.props.style = Some(0);
    let cells = "table style cell and row formatting";
    let parts = "table style row and column formatting";
    for (extra, loss) in [
        (
            r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr>"#,
            parts,
        ),
        (
            r#"<w:tblStylePr w:type="firstCol"><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr></w:tblStylePr>"#,
            parts,
        ),
        (
            r#"<w:tblStylePr w:type="band1Horz"><w:rPr><w:i/></w:rPr></w:tblStylePr>"#,
            parts,
        ),
        (
            r#"<w:tblStylePr w:type="firstRow"><w:tcPr><w:vAlign w:val="top"/></w:tcPr><w:rPr><w:b/></w:rPr></w:tblStylePr>"#,
            parts,
        ),
        (
            r#"<w:tcPr><w:vAlign w:val="top"/><w:textDirection w:val="tbRl"/></w:tcPr>"#,
            cells,
        ),
        (
            r#"<w:tcPr><w:tcBorders><w:tl2br w:val="single"/></w:tcBorders></w:tcPr>"#,
            cells,
        ),
        (
            r#"<w:basedOn w:val="Base"/></w:style><w:style w:type="table" w:styleId="Base"><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr>"#,
            cells,
        ),
    ] {
        let bytes = docx(
            &doc,
            "/word/styles.xml",
            "</w:style>",
            &format!("{extra}</w:style>"),
        );
        for target in [FileFormat::Rtf, FileFormat::Odt] {
            let result = convert(&bytes, target, &Options::new()).unwrap();
            assert!(
                result.report.findings().iter().any(|f| f.reason
                    == Reason::FormattingProperty {
                        name: loss,
                        count: 1
                    }),
                "{target:?} {extra}"
            );
            assert!(
                convert(
                    &bytes,
                    target,
                    &Options::new().on_loss(litchi_convert::OnLoss::Fail)
                )
                .is_err()
            );
        }
    }
}

#[test]
fn only_the_active_shading_colours_count_as_style_losses() {
    use litchi_docx::compose::{Shading, ShadingPattern};
    let green = Some(litchi_core::RGBColor::new(0, 255, 0));
    for (pattern, name, inactive, active) in [
        (0, "clear", "color", "fill"),
        (1, "solid", "fill", "color"),
        (2, "pct5", "fill", "color"),
    ] {
        let mut doc = default_table();
        let Block::Table(t) = &mut doc.body[0] else {
            unreachable!()
        };
        t.props.style = Some(0);
        t.props.shading = Some(Shading {
            color: green,
            fill: green,
            pattern: ShadingPattern(pattern),
        });
        for (color, expected) in [(inactive, pattern == 2), (active, true)] {
            let other = if color == active { inactive } else { active };
            let xml = format!(
                r#"<w:tcPr><w:shd w:val="{name}" w:{color}="FF0000" w:{other}="00FF00"/></w:tcPr></w:style>"#
            );
            let bytes = docx(&doc, "/word/styles.xml", "</w:style>", &xml);
            for target in [FileFormat::Rtf, FileFormat::Odt] {
                let result = convert(&bytes, target, &Options::new()).unwrap();
                assert_eq!(
                    result.report.findings().iter().any(|f| f.reason
                        == Reason::FormattingProperty {
                            name: "table style cell and row formatting",
                            count: 1
                        }),
                    expected,
                    "{target:?} {name} {color}"
                );
            }
        }
    }
}

#[test]
fn an_implicit_table_style_repeating_left_alignment_is_not_a_loss() {
    let source = docx(
        &default_table(),
        "/word/styles.xml",
        "</w:style>",
        r#"<w:trPr><w:jc w:val="left"/></w:trPr></w:style>"#,
    );
    for target in [FileFormat::Rtf, FileFormat::Odt] {
        let result = convert(&source, target, &Options::new()).unwrap();
        assert!(!result.report.findings().iter().any(|f| matches!(
            f.reason,
            Reason::FormattingProperty {
                name: "table style cell and row formatting",
                ..
            }
        )));
    }
}

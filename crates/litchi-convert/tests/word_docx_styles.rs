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
        r#"<w:tblStylePr w:type="firstRow"><w:rPr><w:i/><w:sz w:val="32"/><w:color w:val="124578"/></w:rPr></w:tblStylePr></w:style>"#,
    );
    for target in TARGETS {
        let converted = convert(&source, target, &Options::new()).unwrap();
        let lost = Reason::FormattingProperty {
            name: "table style row and column formatting",
            count: 1,
        };
        assert!(
            !converted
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
                for control in ["\\li300", spacing, "\\b1", "\\i1", "\\fs32"] {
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
            assert_eq!(run.italic, Some(true), "{target:?}");
            assert_eq!(run.size, Some(32), "{target:?}");
            assert_eq!(run.color.flatten().unwrap().g, 0x45, "{target:?}");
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
fn inherited_table_fill_and_borders_survive_conversion() {
    use litchi_convert::OnLoss;
    let mut parent = style("Parent", StyleKind::Table);
    parent.table = Some(TableProps::default());
    let child = Style {
        is_default: true,
        based_on: Some(0),
        table: Some(TableProps::default()),
        ..style("Child", StyleKind::Table)
    };
    for named in [false, true] {
        let row = Row {
            cells: (0..3)
                .map(|i| Cell {
                    props: CellProps {
                        grid_span: 1,
                        width: Some(1800),
                        ..Default::default()
                    },
                    blocks: vec![text(&format!("cell{i}"), ParaProps::default())],
                })
                .collect(),
            ..Default::default()
        };
        let document = Document {
            styles: vec![parent.clone(), child.clone()],
            body: vec![
                Block::Table(Table {
                    props: TableProps {
                        style: named.then_some(1),
                        ..Default::default()
                    },
                    grid: vec![1800; 3],
                    rows: vec![row; 3],
                }),
                text("end", ParaProps::default()),
            ],
            ..Default::default()
        };
        let source = docx(
            &document,
            "/word/styles.xml",
            "</w:style>",
            r#"<w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr>
            <w:tblStylePr w:type="firstRow"><w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="8" w:color="123456"/></w:tcBorders></w:tcPr></w:tblStylePr></w:style>"#,
        );
        for target in TARGETS {
            let options = if target == FileFormat::Doc {
                Options::new()
            } else {
                Options::new().on_loss(OnLoss::Fail)
            };
            let result = convert(&source, target, &options).unwrap();
            if target == FileFormat::Rtf {
                let rtf = String::from_utf8(result.output).unwrap();
                assert_eq!(rtf.matches("\\clcbpat").count(), 9);
                assert_eq!(rtf.matches("\\clbrdrb").count(), 3);
                continue;
            }
            let back = read(&result.output);
            let Block::Table(t) = &back.body[0] else {
                panic!("missing table")
            };
            assert_eq!(t.rows.len(), 3);
            for (r, row) in t.rows.iter().enumerate() {
                assert_eq!(row.cells.len(), 3);
                for c in &row.cells {
                    assert_eq!(c.props.shading.unwrap().fill.unwrap().r, 255, "{target:?}");
                    if r == 0 {
                        assert_eq!(c.props.borders.bottom.unwrap().width, 8, "{target:?}");
                    }
                }
            }
        }
    }
}

#[test]
fn only_a_custom_default_table_style_sets_the_text_size() {
    // Word ignores the run properties of the built-in Normal Table and keeps
    // those of any other default table style.
    for (name, kept) in [("Normal Table", false), ("DefaultTable", true)] {
        let mut doc = Document::default();
        doc.styles.push(Style {
            is_default: true,
            table: Some(TableProps::default()),
            run: RunProps {
                size: Some(36),
                ..Default::default()
            },
            ..style(name, StyleKind::Table)
        });
        doc.body.push(Block::Table(Table {
            grid: vec![2000],
            rows: vec![Row {
                cells: vec![Cell {
                    props: CellProps {
                        grid_span: 1,
                        ..Default::default()
                    },
                    blocks: vec![text("probe", ParaProps::default())],
                }],
                ..Default::default()
            }],
            ..Default::default()
        }));
        let input = compose::write(&doc).unwrap().package.to_bytes().unwrap();
        let rtf = String::from_utf8(
            convert(&input, FileFormat::Rtf, &Options::new())
                .unwrap()
                .output,
        )
        .unwrap();
        let controls = rtf
            .split_once(" probe")
            .unwrap()
            .0
            .rsplit_once("\\pard")
            .unwrap()
            .1;
        assert_eq!(controls.contains("\\fs36"), kept, "{name}: {controls}");
    }
}

#[test]
fn rtf_style_names_have_no_fallback_bytes() {
    let mut doc = Document::default();
    let mut title = style("Überschrift 日本😀", StyleKind::Paragraph);
    title.id = "Head".to_owned();
    doc.styles.push(title);
    doc.body.push(text(
        "Styled",
        ParaProps {
            style: Some(0),
            ..Default::default()
        },
    ));
    let source = compose::write(&doc).unwrap().package.to_bytes().unwrap();
    let out = convert(&source, FileFormat::Rtf, &Options::new())
        .unwrap()
        .output;
    let rtf = String::from_utf8(out).unwrap();
    assert!(
        rtf.contains(r"\uc0 \u220 berschrift \u26085 \u26412 \u-10179 \u-8704 ;"),
        "{rtf}"
    );
}

#[test]
fn unicode_number_labels_from_word_formats_use_the_rtf_table_encoding() {
    let mut doc = list_document();
    doc.numbering.definitions[0].levels[0].text = vec![
        LevelText::Literal("第".into()),
        LevelText::Level(0),
        LevelText::Literal("章".into()),
    ];
    let source = compose::write(&doc).unwrap().package.to_bytes().unwrap();
    for from in [FileFormat::Docx, FileFormat::Doc, FileFormat::Odt] {
        let input = if from == FileFormat::Docx {
            source.clone()
        } else {
            convert(&source, from, &Options::new()).unwrap().output
        };
        let out = convert(&input, FileFormat::Rtf, &Options::new())
            .unwrap()
            .output;
        let rtf = String::from_utf8(out).unwrap();
        assert!(
            rtf.contains(r"\'03\uc0\u31532 \'00\u31456 ;"),
            "{from:?} {rtf}"
        );
        assert_eq!(
            litchi_rtf::Package::from_bytes(rtf.as_bytes())
                .unwrap()
                .text()
                .trim(),
            "item"
        );
    }
}

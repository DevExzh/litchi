mod table_styles;

use super::*;

fn text(text: &str) -> Inline {
    Inline::Text {
        text: text.to_owned(),
        props: RunProps::default(),
    }
}

fn paragraph(inlines: Vec<Inline>) -> Block {
    Block::Paragraph(Paragraph {
        inlines,
        ..Paragraph::default()
    })
}

fn sample() -> Document {
    let mut document = Document::default();
    document.styles.push(Style {
        id: "Normal".to_owned(),
        name: "Normal".to_owned(),
        kind: StyleKind::Paragraph,
        based_on: None,
        next: None,
        linked: None,
        builtin: Some(BuiltinStyle::Normal),
        is_default: true,
        hidden: false,
        semi_hidden: false,
        unhide_when_used: false,
        quick_format: true,
        locked: false,
        priority: None,
        run: RunProps {
            size: Some(22),
            ..RunProps::default()
        },
        paragraph: ParaProps::default(),
        table: None,
    });
    document.styles.push(Style {
        id: "Heading1".to_owned(),
        name: "heading 1".to_owned(),
        based_on: Some(0),
        builtin: Some(BuiltinStyle::Heading(1)),
        is_default: false,
        run: RunProps {
            bold: Some(true),
            ..RunProps::default()
        },
        ..document.styles[0].clone()
    });
    document.numbering.definitions.push(ListDefinition {
        id: 0x1234_5678,
        template: None,
        kind: ListKind::Single,
        levels: vec![ListLevel {
            start: 3,
            format: NumberFormat::DECIMAL,
            text: vec![LevelText::Level(0), LevelText::Literal(".".to_owned())],
            alignment: LevelAlignment::Left,
            suffix: LevelSuffix::Tab,
            restart_after: None,
            legal: false,
            style: None,
            paragraph: ParaProps::default(),
            run: RunProps::default(),
        }],
        name: None,
    });
    document.numbering.instances.push(ListInstance {
        definition: 0,
        start_overrides: vec![(0, 5)],
    });
    document.footnotes.push(Note {
        blocks: vec![paragraph(vec![text("note")])],
    });
    document.comments.push(Comment {
        author: "Ada".to_owned(),
        initials: "A".to_owned(),
        date: None,
        blocks: vec![paragraph(vec![text("remark")])],
    });
    document.body.push(Block::Paragraph(Paragraph {
        props: ParaProps {
            style: Some(1),
            ..ParaProps::default()
        },
        inlines: vec![
            Inline::BookmarkStart {
                id: 0,
                name: "start".to_owned(),
            },
            Inline::CommentStart { index: 0 },
            text("Title"),
            Inline::CommentEnd { index: 0 },
            Inline::CommentReference {
                index: 0,
                props: RunProps::default(),
            },
            Inline::BookmarkEnd { id: 0 },
            Inline::NoteReference {
                kind: NoteKind::Footnote,
                index: 0,
                props: RunProps::default(),
            },
        ],
        ..Paragraph::default()
    }));
    document.body.push(Block::Paragraph(Paragraph {
        props: ParaProps {
            numbering: Some(NumberingRef {
                instance: Some(0),
                level: 0,
            }),
            ..ParaProps::default()
        },
        inlines: vec![
            Inline::FieldBegin(RunProps::default()),
            Inline::FieldCode {
                code: " PAGE ".to_owned(),
                props: RunProps::default(),
            },
            Inline::FieldSeparator(RunProps::default()),
            text("1"),
            Inline::FieldEnd(RunProps::default()),
            Inline::Text {
                text: "added".to_owned(),
                props: RunProps {
                    revision: Some(Revision {
                        kind: RevisionKind::Inserted,
                        author: "Ada".to_owned(),
                        date: None,
                    }),
                    ..RunProps::default()
                },
            },
        ],
        ..Paragraph::default()
    }));
    let inner = Table {
        props: TableProps::default(),
        grid: vec![1000],
        rows: vec![Row {
            props: RowProps::default(),
            cells: vec![Cell {
                props: CellProps {
                    grid_span: 1,
                    ..CellProps::default()
                },
                blocks: vec![paragraph(vec![text("inner")])],
            }],
        }],
    };
    document.body.push(Block::Table(Table {
        props: TableProps::default(),
        grid: vec![2000, 2000],
        rows: vec![Row {
            props: RowProps {
                header: true,
                ..RowProps::default()
            },
            cells: vec![Cell {
                props: CellProps {
                    grid_span: 2,
                    ..CellProps::default()
                },
                blocks: vec![Block::Table(inner), paragraph(vec![])],
            }],
        }],
    }));
    document.body.push(paragraph(vec![text("second section")]));
    document.sections.push(Section {
        end: 2,
        props: SectionProps::default(),
        headers: HeaderFooterSet {
            default: Some(vec![paragraph(vec![text("head one")])]),
            ..HeaderFooterSet::default()
        },
        footers: HeaderFooterSet::default(),
    });
    document.sections.push(Section {
        end: 4,
        props: SectionProps {
            landscape: true,
            page_width: 15_840,
            page_height: 12_240,
            line_pitch: Some(312),
            document_grid: DocumentGrid::LinesAndCharacters,
            ..SectionProps::default()
        },
        headers: HeaderFooterSet {
            first: Some(vec![paragraph(vec![text("first page head")])]),
            ..HeaderFooterSet::default()
        },
        footers: HeaderFooterSet::default(),
    });
    document
}

#[test]
fn written_documents_read_back_unchanged() {
    let document = sample();
    let written = write(&document).unwrap();
    assert!(written.notices.is_empty(), "{:?}", written.notices);
    let bytes = written.package.to_bytes().unwrap();
    let package = crate::Package::from_bytes(&bytes).unwrap();
    let (read_back, notices) = read(&package).unwrap();
    assert!(notices.is_empty(), "{notices:?}");
    for (index, (left, right)) in read_back.body.iter().zip(&document.body).enumerate() {
        assert_eq!(format!("{left:?}"), format!("{right:?}"), "block {index}");
    }
    assert_eq!(read_back.body.len(), document.body.len());
    assert_eq!(read_back.sections, document.sections);
    assert_eq!(read_back.footnotes, document.footnotes);
    assert_eq!(read_back.comments, document.comments);
    assert_eq!(read_back.numbering, document.numbering);
    assert_eq!(read_back.styles[1].run.bold, Some(true));
    assert_eq!(read_back.styles[1].based_on, Some(0));
}

#[test]
fn compose_options_keep_default_and_allow_lower_budgets() {
    let document = Document::default();
    assert!(write(&document).is_ok());
    let options = Options::new().max_xml_attributes(0).unwrap();
    assert!(matches!(
        write_with_options(&document, options),
        Err(crate::Error::ComposeLimit { maximum: 0, .. })
    ));
}

#[test]
fn compose_options_reject_an_immutable_ceiling_overrun() {
    let error = Options::new()
        .max_xml_attributes(xml_minifier::audit::Limits::ATTRIBUTE_CEILING + 1)
        .unwrap_err();
    assert!(matches!(
        error,
        crate::Error::ComposeOptionLimit {
            actual,
            maximum
        } if actual == xml_minifier::audit::Limits::ATTRIBUTE_CEILING + 1
            && maximum == xml_minifier::audit::Limits::ATTRIBUTE_CEILING
    ));
}

#[test]
fn oversized_parts_are_refused_before_reopening() {
    let mut document = Document::default();
    let inline = Inline::Text {
        text: "x".to_owned(),
        props: RunProps {
            underline: Some(Underline::Single),
            ..RunProps::default()
        },
    };
    document.body.push(Block::Paragraph(Paragraph {
        inlines: vec![inline; MAX_PART_ATTRIBUTES + 1],
        ..Paragraph::default()
    }));
    assert!(matches!(
        write(&document),
        Err(crate::Error::ComposeLimit { .. })
    ));
}

#[test]
fn hyperlink_fields_become_hyperlink_elements() {
    let mut document = Document::default();
    document.body.push(paragraph(vec![
        Inline::FieldBegin(RunProps::default()),
        Inline::FieldCode {
            code: "HYPERLINK \"https://example.com/\"".to_owned(),
            props: RunProps::default(),
        },
        Inline::FieldSeparator(RunProps::default()),
        text("link"),
        Inline::FieldEnd(RunProps::default()),
    ]));
    let written = write(&document).unwrap();
    let links = written.package.document().unwrap().hyperlinks().unwrap();
    assert_eq!(links.len(), 1);
    assert_eq!(links[0].url(), Some("https://example.com/"));
    assert!(
        written
            .package
            .document()
            .unwrap()
            .fields()
            .unwrap()
            .is_empty()
    );
}

#[test]
fn tabs_and_line_ends_in_run_text_become_tab_and_break_elements() {
    let mut document = Document::default();
    document.body.push(paragraph(vec![
        text(" a\tb\r\nc  d\re"),
        Inline::TextBox {
            text: "box\tcell\rnext".to_owned(),
            floating: None,
            props: RunProps::default(),
        },
    ]));
    let written = write(&document).unwrap();
    let bytes = written.package.to_bytes().unwrap();
    let package = crate::Package::from_bytes(&bytes).unwrap();
    let (read_back, _) = read(&package).unwrap();
    let Block::Paragraph(paragraph) = &read_back.body[0] else {
        panic!("{:?}", read_back.body[0]);
    };
    let shown = paragraph
        .inlines
        .iter()
        .map(|inline| match inline {
            Inline::Text { text, .. } => text.clone(),
            Inline::Tab(_) => "<tab>".to_owned(),
            Inline::Break {
                kind: BreakKind::Line,
                ..
            } => "<br>".to_owned(),
            other => format!("{other:?}"),
        })
        .collect::<String>();
    assert_eq!(shown, " a<tab>b<br>c  d<br>ebox<tab>cell<br>next");
}

/// The package of `document` with another payload for one part.
fn with_part(document: &Document, part: &str, payload: String) -> crate::Package {
    with_parts(document, &[(part, payload)])
}

fn with_parts(document: &Document, parts: &[(&str, String)]) -> crate::Package {
    let bytes = write(document).unwrap().package.to_bytes().unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let payloads = parts
        .iter()
        .map(|(part, payload)| {
            let uri = litchi_opc::PackURI::new(*part).unwrap();
            (uri, payload.clone().into_bytes())
        })
        .collect();
    package.replace_part_payloads(payloads).unwrap();
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    crate::Package::from_bytes(&output).unwrap()
}

const NAMESPACE: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main""#;

/// Reading that compares every definition with every other one takes minutes.
#[test]
fn many_linked_lists_and_conditional_table_styles_read_in_linear_time() {
    let lists: String = (0..40_000)
        .map(|index| {
            format!(
                r#"<w:abstractNum w:abstractNumId="{index}"><w:numStyleLink w:val="Q"/></w:abstractNum>"#
            )
        })
        .collect();
    let numbering = format!(
        r#"<w:numbering {NAMESPACE}>{lists}<w:abstractNum w:abstractNumId="50000"><w:styleLink w:val="Q"/><w:lvl w:ilvl="0"><w:start w:val="7"/></w:lvl></w:abstractNum></w:numbering>"#
    );
    let (result, _) = read(&with_part(&sample(), "/word/numbering.xml", numbering)).unwrap();
    let definitions = &result.numbering.definitions;
    assert_eq!(definitions.len(), 40_001);
    assert_eq!(definitions[39_999].levels[0].start, 7);

    let mut document = Document::default();
    let plain = Table {
        props: TableProps {
            style: Some(20_000),
            ..TableProps::default()
        },
        rows: vec![Row {
            cells: vec![Cell {
                blocks: vec![paragraph(vec![text("cell")])],
                ..Cell::default()
            }],
            ..Row::default()
        }],
        ..Table::default()
    };
    document.body = (0..10_000).map(|_| Block::Table(plain.clone())).collect();
    let style = |index: usize, content: &str| {
        format!(
            r#"<w:style w:type="table" w:styleId="S{index}"><w:name w:val="S{index}"/>{content}</w:style>"#
        )
    };
    let styles: String = (0..20_000)
        .map(|index| style(index, r#"<w:tblStylePr w:type="firstRow"/>"#))
        .chain([style(20_000, "")])
        .collect();
    document.styles = (0..=20_000)
        .map(|index| Style {
            id: format!("S{index}"),
            name: format!("S{index}"),
            kind: StyleKind::Table,
            ..sample().styles[0].clone()
        })
        .collect();
    let package = with_part(
        &document,
        "/word/styles.xml",
        format!(r#"<w:styles {NAMESPACE}>{styles}</w:styles>"#),
    );
    let (result, notices) = read(&package).unwrap();
    assert_eq!(result.body.len(), 10_000);
    assert!(notices.is_empty(), "{notices:?}");
}

#[test]
fn a_style_brings_its_list() {
    let styles = format!(
        r#"<w:styles {NAMESPACE}><w:style w:type="paragraph" w:styleId="L"><w:name w:val="L"/><w:pPr><w:numPr><w:numId w:val="4"/></w:numPr></w:pPr></w:style></w:styles>"#
    );
    let numbering = format!(
        r#"<w:numbering {NAMESPACE}><w:abstractNum w:abstractNumId="3"><w:lvl w:ilvl="0"><w:start w:val="7"/><w:pStyle w:val="L"/></w:lvl></w:abstractNum><w:num w:numId="4"><w:abstractNumId w:val="3"/></w:num></w:numbering>"#
    );
    let package = with_parts(
        &sample(),
        &[
            ("/word/numbering.xml", numbering),
            ("/word/styles.xml", styles),
        ],
    );
    let (result, _) = read(&package).unwrap();
    assert_eq!(
        result.styles[0].paragraph.numbering,
        Some(NumberingRef {
            instance: Some(0),
            level: 0,
        })
    );
    assert_eq!(result.numbering.definitions[0].levels[0].style, Some(0));
}

fn lost_properties(package: &crate::Package) -> Vec<(&'static str, u32)> {
    let mut lost: Vec<_> = read(package)
        .unwrap()
        .1
        .iter()
        .filter_map(|notice| match notice.cause {
            Cause::Property { name, count } => Some((name, count)),
            _ => None,
        })
        .collect();
    lost.sort_unstable();
    lost
}

/// Styles, rows, sections and settings hold formatting with no place in the
/// model, or the same elements without an effect.
#[test]
fn only_formatting_with_an_effect_is_named() {
    let read = |on: bool| {
        let pick = |yes: &'static str, no: &'static str| if on { yes } else { no };
        let styles = format!(
            r#"<w:styles {NAMESPACE}><w:style w:type="table" w:styleId="A"><w:name w:val="A"/><w:tblPr><w:tblCellSpacing w:w="20" w:type="dxa"/></w:tblPr><w:tcPr><w:shd w:val="clear" w:fill="{}"/></w:tcPr></w:style><w:style w:type="table" w:styleId="B"><w:name w:val="B"/><w:basedOn w:val="A"/></w:style></w:styles>"#,
            pick("FFF2CC", "auto")
        );
        let body = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="B"/></w:tblPr><w:tr><w:trPr><w:hidden w:val="{}"/><w:tblCellSpacing w:w="{}" w:type="dxa"/></w:trPr><w:tc><w:tcPr><w:tcBorders><w:tr2bl w:val="{}"/></w:tcBorders></w:tcPr><w:p><w:hyperlink w:anchor="x" w:tooltip="{}"><w:r><w:t>x</w:t></w:r></w:hyperlink></w:p></w:tc></w:tr></w:tbl><w:p/><w:sectPr><w:pgMar w:left="{}" w:right="700"/><w:paperSrc w:first="{}" w:other="0"/><w:pgNumType{}/></w:sectPr>"#,
            pick("1", "0"),
            pick("40", "20"),
            pick("single", "nil"),
            pick("tip", ""),
            pick("900", "700"),
            pick("7", "0"),
            pick(r#" w:chapStyle="1""#, ""),
        );
        let settings = format!(
            r#"<w:settings {NAMESPACE}><w:mirrorMargins/><w:autoHyphenation w:val="{}"/></w:settings>"#,
            pick("true", "false")
        );
        lost_properties(&with_parts(
            &sample(),
            &[
                (
                    "/word/document.xml",
                    format!("<w:document {NAMESPACE}><w:body>{body}</w:body></w:document>"),
                ),
                ("/word/styles.xml", styles),
                ("/word/settings.xml", settings),
            ],
        ))
    };
    assert_eq!(read(false), []);
    assert_eq!(
        read(true),
        [
            ("automatic hyphenation", 1),
            ("chapter page numbers", 1),
            ("diagonal cell lines", 1),
            ("hidden table rows", 1),
            ("link tooltips", 1),
            ("mirrored margins", 1),
            ("paper source", 1),
            ("row cell spacing", 1),
        ]
    );
}

#[test]
fn formatting_without_a_place_in_the_model_is_named() {
    const W14: &str = r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;
    let body = r#"<w:permStart w:id="1"/><w:p><w:pPr><w:framePr/><w:snapToGrid w:val="0"/><w:textAlignment w:val="top"/></w:pPr><w:r><w:rPr><w14:shadow w14:blurRad="1"/><w14:glow w14:rad="1"/></w:rPr><w:fldChar w:fldCharType="begin"><w:ffData/></w:fldChar></w:r><w:r><w:rPr><w14:glow w14:rad="1"/></w:rPr></w:r></w:p><w:tbl><w:tblPr><w:tblpPr/></w:tblPr><w:tr><w:trPr><w:gridAfter w:val="1"/></w:trPr><w:tc><w:tcPr><w:hideMark/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:sectPr><w:footnotePr><w:numStart w:val="3"/></w:footnotePr><w:pgBorders><w:top w:val="single"/></w:pgBorders></w:sectPr>"#;
    let package = with_part(
        &sample(),
        "/word/document.xml",
        format!("<w:document {NAMESPACE} {W14}><w:body>{body}</w:body></w:document>"),
    );
    assert_eq!(
        lost_properties(&package),
        [
            ("editing permissions", 1),
            ("form field settings", 1),
            ("ignored cell mark", 1),
            ("numbering of notes", 1),
            ("page borders", 1),
            ("skipped table columns", 1),
            ("table position", 1),
            ("text effects", 3),
            ("text frame", 1),
            ("text off the grid", 1),
            ("vertical text alignment", 1),
        ]
    );
}

#[test]
fn only_nil_switches_a_cell_line_off() {
    let body = r#"<w:tbl><w:tblPr><w:tblBorders><w:top w:val="none"/></w:tblBorders></w:tblPr><w:tr><w:tc><w:tcPr><w:tcBorders><w:top w:val="nil"/><w:bottom w:val="none"/></w:tcBorders></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:p/>"#;
    let package = with_part(
        &sample(),
        "/word/document.xml",
        format!("<w:document {NAMESPACE}><w:body>{body}</w:body></w:document>"),
    );
    let (document, _) = read(&package).unwrap();
    let Block::Table(table) = &document.body[0] else {
        panic!("a table")
    };
    let off = |line: Option<Border>| line.map(|line| line.style == BorderStyle::None);
    assert_eq!(off(table.props.borders.top), Some(true));
    let lines = table.rows[0].cells[0].props.borders;
    assert_eq!((off(lines.top), off(lines.bottom)), (Some(true), None));

    let package = write(&document).unwrap().package;
    let part = package
        .opc_package()
        .get_part(&litchi_opc::PackURI::new("/word/document.xml").unwrap())
        .unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    assert!(
        xml.contains(r#"<w:tcBorders><w:top w:val="nil"/></w:tcBorders>"#),
        "{xml}"
    );
}

#[test]
fn vml_pictures_carry_their_crops() {
    let mut document = Document::default();
    document.images.push(ImageData {
        kind: ImageKind::Png,
        bytes: b"\x89PNG\r\n\x1a\n".to_vec(),
    });
    document.body.push(Block::Paragraph(Paragraph {
        inlines: vec![Inline::Picture(Picture {
            image: 0,
            width: 914_400,
            height: 914_400,
            floating: None,
            description: None,
            props: Default::default(),
        })],
        ..Default::default()
    }));
    let source = write(&document).unwrap().package;
    let part = "/word/document.xml";
    let xml = source.part_xml(part).unwrap().unwrap();
    let xml = std::str::from_utf8(&xml).unwrap();
    let id = xml.split("r:embed=\"").nth(1).unwrap();
    let id = &id[..id.find('"').unwrap()];
    let read = |crop: &str| {
        let payload = format!(
            r#"<w:document {NAMESPACE} xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:pict><v:shape style="width:72pt;height:72pt"><v:imagedata r:id="{id}" {crop}/></v:shape></w:pict></w:r></w:p></w:body></w:document>"#
        );
        let (_, resources, notices) = read_extended(&with_part(&document, part, payload)).unwrap();
        (resources.picture_crops.resolve(0), notices.len())
    };
    let crop = r#"cropleft=".25" croptop="-6554f" cropright="12.5%""#;
    assert_eq!(read(crop), ((0, [25_000, -10_001, 12_500, 0]), 0));
    assert_eq!(read(""), ((0, [0; 4]), 0));
    assert_eq!(read(r#"cropleft="x""#), ((0, [0; 4]), 1));
}

use super::*;
use crate::document::{ElementStep, Error, raw};
use litchi_core::Position;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const TEXT: &str = "<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r><w:r><w:t>Visible</w:t></w:r></w:p>";

fn tree(ns: &str, body: &str) -> raw::Tree {
    let xml = format!(
        r#"<w:document xmlns:w="{ns}" xmlns:q="{ns}" xmlns:v="urn:vendor" xmlns:mc="{MC}"><w:body>{body}</w:body></w:document>"#
    );
    raw::Tree::from_xml(xml.into_bytes(), raw::Limits::default()).unwrap()
}

fn paths() -> (ElementPath, ElementPath) {
    let first = Position::new(0);
    let table = ElementPath::new([ElementStep::Table(first)]);
    let cell = table
        .child(ElementStep::Row(first))
        .child(ElementStep::Cell(first));
    (table, cell)
}

#[test]
fn table_layout_is_ordered_and_reversible() {
    let body = format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="0020"/></w:tblPr><w:tblGrid/><w:tr><w:tc><w:tcPr><w:tcW w:w="400"/><w:hideMark/></w:tcPr>{TEXT}</w:tc></w:tr></w:tbl>"#
    );
    for ns in [W, STRICT] {
        let (table, cell) = paths();
        let mut edit = tree(ns, &body);
        let original = edit.source().xml_bytes().to_vec();
        let mut update = TableLayoutUpdate {
            top: Some(Twips(50)),
            right: Some(Twips(60)),
            bottom: Some(Twips(70)),
            left: Some(Twips(80)),
            justification: Some(TableJustification::Center),
            layout: Some(TableLayout::Fixed),
            ..Default::default()
        };
        edit.set_table_layout_at(&table, &update).unwrap();
        update.layout = None;
        update.justification = None;
        update.vertical_align = Some(VerticalJc::Bottom);
        edit.set_table_layout_at(&cell, &update).unwrap();
        let (left, right) = if ns == W {
            ("left", "right")
        } else {
            ("start", "end")
        };
        let [t, l, b, r] = if ns == W {
            ["50", "80", "70", "60"]
        } else {
            ["2.50pt", "4.00pt", "3.50pt", "3.00pt"]
        };
        let sides = format!(
            r#"<w:top w:w="{t}" w:type="dxa"/><w:{left} w:w="{l}" w:type="dxa"/><w:bottom w:w="{b}" w:type="dxa"/><w:{right} w:w="{r}" w:type="dxa"/>"#
        );
        let expected = String::from_utf8(original.clone()).unwrap()
            .replace("<w:tblLook", &format!(r#"<w:jc w:val="center"/><w:tblLayout w:type="fixed"/><w:tblCellMar>{sides}</w:tblCellMar><w:tblLook"#))
            .replace("<w:hideMark", &format!(r#"<w:tcMar>{sides}</w:tcMar><w:vAlign w:val="bottom"/><w:hideMark"#));
        assert_eq!(edit.projected().xml_bytes(), expected.as_bytes());
        let patch = edit.patch().unwrap();
        let restored = patch.inverse().apply(edit.projected()).unwrap();
        assert_eq!(restored.xml_bytes(), original);
    }
}

#[test]
fn table_layout_preserves_aliases_and_namespace_declarations() {
    let (_, cell) = paths();
    let mut edit = tree(
        W,
        r#"<w:tbl><w:tr><w:tc><q:tcPr><q:tcMar><q:start xmlns:z="urn:z" q:w="0&#56;0" q:type="dxa"> </q:start></q:tcMar></q:tcPr><w:p/></w:tc></w:tr></w:tbl>"#,
    );
    let mut change = TableLayoutUpdate {
        left: Some(Twips(80)),
        ..Default::default()
    };
    edit.set_table_layout_at(&cell, &change).unwrap();
    assert_eq!(edit.projected().xml_bytes(), edit.source().xml_bytes());
    change.left = Some(Twips(81));
    edit.set_table_layout_at(&cell, &change).unwrap();
    let expected = std::str::from_utf8(edit.source().xml_bytes())
        .unwrap()
        .replace("0&#56;0", "81");
    assert_eq!(edit.projected().xml_bytes(), expected.as_bytes());
}

#[test]
fn table_layout_refuses_competing_or_unowned_properties_before_equality() {
    let (_, cell) = paths();
    let change = TableLayoutUpdate {
        top: Some(Twips(123)),
        vertical_align: Some(VerticalJc::Center),
        ..Default::default()
    };
    let escaped = W.replace("main", "ma&#105;n");
    for props in [
        r#"<w:vAlign w:val="center"/><q:vAlign q:val="bottom"/>"#.into(),
        format!(r#"<w:vAlign w:val="center"/><x:vAlign xmlns:x="{escaped}" x:val="bottom"/>"#),
        format!(r#"<w:vAlign xmlns:x="{escaped}" x:val="bottom"/>"#),
        r#"<q:vAlign xmlns:w="urn:rebound" q:val="center"/>"#.into(),
        r#"<w:vAlign w:val="center" v:private="preserve"/>"#.into(),
        r#"<w:vAlign w:val="center"><v:extLst/></w:vAlign>"#.into(),
        r#"<w:vAlign w:val="center">retain me</w:vAlign>"#.into(),
        r#"<w:tcMar><w:top w:w="123"><![CDATA[hidden]]></w:top></w:tcMar>"#.into(),
        r#"<w:tcMar><w:start w:w="40"/><w:left w:w="40"/></w:tcMar>"#.into(),
        r#"<mc:AlternateContent><mc:Choice Requires="v"><w:vAlign w:val="top"/></mc:Choice><mc:Fallback><w:vAlign w:val="center"/></mc:Fallback></mc:AlternateContent>"#.into(),
    ] {
        let mut edit = tree(W, &format!("<w:tbl><w:tr><w:tc><w:tcPr>{props}</w:tcPr>{TEXT}</w:tc></w:tr></w:tbl>"));
        assert!(matches!(edit.set_table_layout_at(&cell, &change), Err(Error::Document(crate::Error::Refused(_)))), "{props}");
        assert_eq!(edit.projected().xml_bytes(), edit.source().xml_bytes());
    }
}

#[test]
fn table_layout_refuses_grid_ordinal_disagreement() {
    let (_, cell) = paths();
    let change = TableLayoutUpdate {
        top: Some(Twips(24)),
        ..Default::default()
    };
    let row = "<w:tr><w:tc><w:p/></w:tc></w:tr>";
    for prefix in [
        row.replace("w:tr", "q:tr"),
        r#"<w:tr xmlns:w="urn:other"><w:tc/></w:tr>"#.to_owned(),
        format!(
            r#"<q:tr xmlns:q="{}"><q:tc/></q:tr>"#,
            W.replace("main", "ma&#105;n")
        ),
        format!("<w:sdt><w:sdtContent>{row}</w:sdtContent></w:sdt>"),
        format!("<v:wrap>{row}</v:wrap>"),
    ] {
        let mut edit = tree(W, &format!("<w:tbl>{prefix}{row}</w:tbl>"));
        assert!(
            matches!(
                edit.set_table_layout_at(&cell, &change),
                Err(Error::Document(crate::Error::Refused(_)))
            ),
            "{prefix}"
        );
        assert_eq!(edit.projected().xml_bytes(), edit.source().xml_bytes());
    }
}

#[test]
fn table_layout_extended_scalars_are_ordered_and_reversible() {
    let (table, cell) = paths();
    for ns in [W, STRICT] {
        let body = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><q:tblW q:w="0" q:type="auto"/><w:tblLook w:val="0020"/><q:tblCaption q:val="Old"/></w:tblPr><w:tblGrid/><w:tr><w:tc><w:tcPr><w:vAlign w:val="bottom"/></w:tcPr>{TEXT}</w:tc></w:tr></w:tbl>"#
        );
        let mut edit = tree(ns, &body);
        let change = TablePropertyUpdate {
            width: Some(Width::Percent(2513)),
            indent: Some(Twips(-23)),
            cell_spacing: Some(Twips(55)),
            column_band_size: Some(2),
            row_band_size: Some(3),
            caption: Some("A & B".into()),
            description: Some("中\nع".into()),
            ..Default::default()
        };
        let direction = if ns == W {
            TextDirection::TbRl
        } else {
            TextDirection::Rl
        };
        let flow = TablePropertyUpdate {
            text_direction: Some(direction),
            ..Default::default()
        };
        let (pct, spacing, indent) = if ns == W {
            ("2513", "55", "-23")
        } else {
            ("50.26%", "2.75pt", "-1.15pt")
        };
        let expected = format!(
            r#"<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblStyleRowBandSize w:val="3"/><w:tblStyleColBandSize w:val="2"/><q:tblW q:w="{pct}" q:type="pct"/><w:tblCellSpacing w:w="{spacing}" w:type="dxa"/><w:tblInd w:w="{indent}" w:type="dxa"/><w:tblLook w:val="0020"/><q:tblCaption q:val="A &amp; B"/><w:tblDescription w:val="中&#10;ع"/></w:tblPr><w:tblGrid/><w:tr><w:tc><w:tcPr><w:textDirection w:val="{}"/><w:vAlign w:val="bottom"/></w:tcPr>{TEXT}</w:tc></w:tr></w:tbl>"#,
            direction.as_str()
        );
        for _ in 0..2 {
            edit.set_table_properties_at(&table, &change).unwrap();
            edit.set_table_properties_at(&cell, &flow).unwrap();
            assert_eq!(
                edit.projected().xml_bytes(),
                tree(ns, &expected).source().xml_bytes()
            );
        }
        let restored = edit
            .patch()
            .unwrap()
            .inverse()
            .apply(edit.projected())
            .unwrap();
        assert_eq!(restored.xml_bytes(), edit.source().xml_bytes());
    }
}

#[test]
fn table_layout_extended_scalars_refuse_unowned_content_even_on_equal_values() {
    let (table, cell) = paths();
    let change = TablePropertyUpdate {
        width: Some(Width::Twips(Twips(55))),
        caption: Some("A".into()),
        ..Default::default()
    };
    let flow = TablePropertyUpdate {
        text_direction: Some(TextDirection::TbRl),
        ..Default::default()
    };
    let escaped = W.replace("main", "ma&#105;n");
    for prop in [
        r#"<w:tblW w:w="55" v:x="retain"/>"#.into(),
        r#"<q:tblW xmlns:w="urn:other" q:w="55"/>"#.into(),
        r#"<w:tblCaption w:val="A"><w:r/></w:tblCaption>"#.into(),
        r#"<w:tblCaption w:val="A"/><q:tblCaption q:val="A"/>"#.into(),
        format!(r#"<w:tblCaption xmlns:x="{escaped}" x:val="A"/>"#),
        format!(r#"<x:tblCaption xmlns:x="{escaped}" w:val="A"/>"#),
        r#"<mc:AlternateContent><mc:Fallback><w:tblCaption w:val="A"/></mc:Fallback></mc:AlternateContent>"#.into(),
    ] {
        let mut edit=tree(W, &format!("<w:tbl><w:tblPr>{prop}</w:tblPr><w:tr><w:tc>{TEXT}</w:tc></w:tr></w:tbl>"));
        assert!(edit.set_table_properties_at(&table, &change).is_err(), "{prop}");
        assert_eq!(edit.source().xml_bytes(),edit.projected().xml_bytes());
    }
    let body = format!("<w:tbl><w:tr><w:tc>{TEXT}</w:tc></w:tr></w:tbl>");
    for caption in ["", "PRIVATE\u{0}"] {
        let invalid = TablePropertyUpdate {
            caption: Some(caption.into()),
            ..change.clone()
        };
        let mut edit = tree(W, &body);
        assert!(!format!("{invalid:?}").contains("PRIVATE"));
        assert!(edit.set_table_properties_at(&table, &invalid).is_err());
        assert_eq!(edit.source().xml_bytes(), edit.projected().xml_bytes());
    }
    let mut edit = tree(STRICT, &body);
    assert!(edit.set_table_properties_at(&cell, &flow).is_err());
    assert!(edit.set_table_properties_at(&table, &flow).is_err());
    assert!(edit.set_table_properties_at(&cell, &change).is_err());
    assert_eq!(edit.source().xml_bytes(), edit.projected().xml_bytes());
    let fields = format!(
        r#"<w:p><w:r><q:fldChar q:fldCharType="begin"/><w:fldChar w:fldCharType="separate"/></w:r></w:p>{body}<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
    );
    let mut edit = tree(W, &fields);
    assert!(edit.set_table_properties_at(&table, &change).is_err());
    assert!(edit.set_table_properties_at(&cell, &flow).is_err());
    assert_eq!(edit.source().xml_bytes(), edit.projected().xml_bytes());
}

#[test]
fn closed_fields_before_the_table_row_and_cell_preserve_ownership() {
    let field = r#"<w:p><w:r><q:fldChar w:fldCharType="begin"/><w:fldChar q:fldCharType="begin"/><w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="separate"/><w:t>1</w:t><w:fldChar w:fldCharType="&#101;nd"/></w:r></w:p>"#;
    let body = format!(
        "{field}<w:tbl><w:tr><w:tc>{field}</w:tc></w:tr><w:tr><w:tc>{field}</w:tc><w:tc>{TEXT}</w:tc></w:tr></w:tbl>"
    );
    let cell = paths()
        .0
        .child(ElementStep::Row(Position::new(1)))
        .child(ElementStep::Cell(Position::new(1)));
    for ns in [W, STRICT] {
        let mut edit = tree(ns, &body);
        edit.format_cell_at(&cell, &mut |c| c.no_wrap = Some(true))
            .unwrap();
        let expected = body.replace(TEXT, &format!("<w:tcPr><w:noWrap/></w:tcPr>{TEXT}"));
        assert_eq!(
            edit.projected().xml_bytes(),
            tree(ns, &expected).source().xml_bytes()
        );
        let restored = edit
            .patch()
            .unwrap()
            .inverse()
            .apply(edit.projected())
            .unwrap();
        assert_eq!(restored.xml_bytes(), edit.source().xml_bytes());
    }
}

#[test]
fn ambiguous_fields_cannot_establish_cell_ownership() {
    let begin = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
    let sep = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
    let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let target = format!("<w:tc>{TEXT}</w:tc>");
    let mut prefixes = vec![
        format!("{end}{begin}"),
        format!("{begin}{begin}{end}"),
        format!("{begin}{sep}{sep}{end}"),
        sep.to_owned(),
        format!(r#"{begin}<w:r><v:fldChar w:fldCharType="end"/></w:r>"#),
        format!(r#"{begin}<w:r><w:fldChar v:fldCharType="end"/></w:r>"#),
        format!(r#"{begin}<w:r><w:fldChar w:fldCharType="end" q:fldCharType="end"/></w:r>"#),
        format!(
            "<mc:AlternateContent><mc:Fallback>{begin}{end}</mc:Fallback></mc:AlternateContent>"
        ),
    ];
    for name in ["ins", "del", "moveFrom", "moveTo"] {
        prefixes.push(format!("<q:{name}>{begin}{end}</q:{name}>"));
    }
    let second = paths()
        .0
        .child(ElementStep::Row(Position::new(0)))
        .child(ElementStep::Cell(Position::new(1)));
    let refuse = |body: &str, path: &ElementPath| {
        let mut edit = tree(W, body);
        assert!(
            edit.format_cell_at(path, &mut |c| c.no_wrap = Some(true))
                .is_err(),
            "{body}"
        );
        assert_eq!(edit.projected().xml_bytes(), edit.source().xml_bytes());
    };
    for prefix in prefixes {
        refuse(
            &format!("<w:tbl><w:tr><w:tc><w:p>{prefix}</w:p></w:tc>{target}</w:tr></w:tbl>"),
            &second,
        );
    }
    // Closing the field in a preceding cell cannot repair an open ancestor.
    let row = format!("<w:tr><w:tc><w:p>{end}</w:p></w:tc>{target}</w:tr>");
    refuse(&format!("<w:p>{begin}</w:p><w:tbl>{row}</w:tbl>"), &second);
    let second_row = paths()
        .0
        .child(ElementStep::Row(Position::new(1)))
        .child(ElementStep::Cell(Position::new(1)));
    refuse(
        &format!("<w:tbl><w:tr><w:tc><w:p>{begin}</w:p></w:tc></w:tr>{row}</w:tbl>"),
        &second_row,
    );
}

#[test]
fn table_layout_writes_exact_dimensions_even_when_the_read_value_has_rounded() {
    let (table, cell) = paths();
    for ns in [W, STRICT] {
        let body = format!(
            r#"<w:tbl><w:tblPr><q:tblW q:type="pct" w:w="49.9&#57;%"/><w:tblCellSpacing w:type="dxa" w:w="1.02pt"/><w:tblInd w:type="dxa" w:w="-1.02pt"/><w:tblCellMar><w:top w:w="20.1" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid/><w:tr><w:tc><w:tcPr><w:tcMar><w:top w:w="0.014in" w:type="dxa"/></w:tcMar></w:tcPr>{TEXT}</w:tc></w:tr></w:tbl>"#
        );
        let mut edit = tree(ns, &body);
        let padding = TableLayoutUpdate {
            top: Some(Twips(20)),
            ..Default::default()
        };
        let change = TablePropertyUpdate {
            width: Some(Width::Percent(2500)),
            cell_spacing: Some(Twips(20)),
            indent: Some(Twips(-20)),
            layout: padding,
            ..Default::default()
        };
        let (width, positive, negative) = if ns == W {
            ("2500", "20", "-20")
        } else {
            ("50.00%", "1.00pt", "-1.00pt")
        };
        let expected = body
            .replace("49.9&#57;%", width)
            .replace("-1.02pt", negative)
            .replace("1.02pt", positive)
            .replace("20.1", positive)
            .replace("0.014in", positive);
        for _ in 0..2 {
            edit.set_table_properties_at(&table, &change).unwrap();
            edit.set_table_layout_at(&cell, &padding).unwrap();
            assert_eq!(
                edit.projected().xml_bytes(),
                tree(ns, &expected).source().xml_bytes()
            );
        }
        let restored = edit
            .patch()
            .unwrap()
            .inverse()
            .apply(edit.projected())
            .unwrap();
        assert_eq!(restored.xml_bytes(), edit.source().xml_bytes());
    }
}

#[test]
fn table_layout_preserves_equivalent_units_and_rewrites_fractional_twips() {
    let (table, _) = paths();
    for ns in [W, STRICT] {
        for (kind, raw, exact, value) in [
            ("dxa", "01.000in", true, Width::Twips(Twips(1440))),
            ("dxa", "25.40mm", true, Width::Twips(Twips(1440))),
            ("dxa", "2.540000cm", true, Width::Twips(Twips(1440))),
            ("dxa", "6pc", true, Width::Twips(Twips(1440))),
            ("dxa", "6pi", true, Width::Twips(Twips(1440))),
            ("dxa", "7&#50;.0pt", true, Width::Twips(Twips(1440))),
            (
                "dxa",
                "1.00000000000000000001in",
                false,
                Width::Twips(Twips(1440)),
            ),
            ("dxa", "1439.99", false, Width::Twips(Twips(1440))),
            ("pct", "2501.0", true, Width::Percent(2501)),
            ("pct", "50.0200%", true, Width::Percent(2501)),
            ("pct", "2500.99", false, Width::Percent(2501)),
            ("pct", "50.01%", false, Width::Percent(2501)),
        ] {
            let body = format!(
                r#"<w:tbl><w:tblPr><w:tblW w:type="{kind}" w:w="{raw}"/></w:tblPr><w:tr><w:tc>{TEXT}</w:tc></w:tr></w:tbl>"#
            );
            let mut edit = tree(ns, &body);
            let change = TablePropertyUpdate {
                width: Some(value),
                ..Default::default()
            };
            edit.set_table_properties_at(&table, &change).unwrap();
            assert_eq!(
                edit.projected().xml_bytes() == edit.source().xml_bytes(),
                exact,
                "{raw}"
            );
            let once = edit.projected().xml_bytes().to_vec();
            edit.set_table_properties_at(&table, &change).unwrap();
            assert_eq!(edit.projected().xml_bytes(), once);
        }
    }
}

#[test]
fn table_layout_rejects_oversized_escaped_attributes_before_staging() {
    let (table, _) = paths();
    let too_many_quotes = "\"".repeat(174_763);
    for original in [
        "",
        r#"<w:tblCaption w:val="previous"/><w:tblDescription w:val="details"/>"#,
    ] {
        let mut edit = tree(
            W,
            &format!(
                "<w:tbl><w:tblPr>{original}</w:tblPr><w:tr><w:tc>{TEXT}</w:tc></w:tr></w:tbl>"
            ),
        );
        for (caption, description) in [
            (Some("a".repeat(1_048_577)), None),
            (None, Some(too_many_quotes.clone())),
        ] {
            let update = TablePropertyUpdate {
                caption,
                description,
                indent: Some(Twips(500)),
                ..Default::default()
            };
            assert!(matches!(
                edit.set_table_properties_at(&table, &update),
                Err(Error::Document(crate::Error::BlockReadLimit {
                    resource: "attribute bytes",
                    maximum: 1_048_576,
                    ..
                }))
            ));
            assert_eq!(edit.projected().xml_bytes(), edit.source().xml_bytes());
        }
    }
}

#[test]
fn cell_borders_follow_conformance_and_leave_alternate_content_intact() {
    use crate::properties::{Border, BorderStyle};
    let (_, path) = paths();
    let alternate = r#"<mc:AlternateContent><mc:Choice Requires="v"><v:private/></mc:Choice><mc:Fallback><w:p/></mc:Fallback></mc:AlternateContent>"#;
    let body = format!(
        r#"<w:tbl><w:tr><w:tc><w:tcPr><w:vAlign w:val="top"/><v:custom/></w:tcPr>{alternate}<w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>"#
    );
    for (ns, left, right) in [(W, "left", "right"), (STRICT, "start", "end")] {
        let mut edit = tree(ns, &body);
        let original = String::from_utf8(edit.source().xml_bytes().to_vec()).unwrap();
        edit.format_cell_at(&path, &mut |cell| {
            let b = cell.borders.get_or_insert_default();
            b.left = Some(Border::new(BorderStyle::from_xml("single").unwrap()));
            b.right = b.left;
            cell.no_wrap = Some(true);
        })
        .unwrap();
        let expected = original.replace("<w:vAlign", &format!(r#"<w:tcBorders><w:{left} w:val="single"/><w:{right} w:val="single"/></w:tcBorders><w:noWrap/><w:vAlign"#));
        assert_eq!(edit.projected().xml_bytes(), expected.as_bytes());
    }
}

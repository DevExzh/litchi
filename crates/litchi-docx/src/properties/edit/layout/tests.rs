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

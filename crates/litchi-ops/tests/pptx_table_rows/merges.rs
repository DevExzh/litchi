//! Grid edits across merged cells.
use super::{Code, TABLE, fixture, open, prop, props, text};
use litchi_ops::{
    BatchItem, File, Key, Props,
    batch::{Options, Unsupported},
};

#[test]
fn covered_seeds_are_named_and_warning_mode_keeps_visible_assignments() {
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (kind, anchor, span, key, other, visible) in [
        (
            "tr",
            "/slide[1]/table[1]/tr[1]/tc[2]",
            "rowspan",
            "C2",
            ("c1", "visible"),
            "/slide[1]/table[1]/tr[2]/tc[1]",
        ),
        (
            "col",
            "/slide[1]/table[1]/tr[2]/tc[1]",
            "colspan",
            "Text",
            ("width", "2cm"),
            "/slide[1]/table[1]/col[2]",
        ),
    ] {
        let file = open(&fixture(), false)
            .set(anchor, props! {Key::wire(span)=>2})
            .unwrap();
        let before = file.to_bytes().unwrap();
        let mut item = BatchItem::new("add");
        item.kind = Some(kind.into());
        item.parent = Some(TABLE.into());
        item.index = Some(1);
        item.props = Some(Props::from_wire([other, (key, "hidden")]));
        let error = file.apply(&item).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(key));
        assert!(file.to_bytes().unwrap() == before);
        let saved = file.apply_with(&item, &warn).unwrap();
        assert_eq!(saved.value().warnings.len(), 1);
        assert_eq!(saved.value().warnings[0].property_wire(), Some(key));
        let changed = saved.file();
        assert_eq!(prop(changed, anchor, span).as_deref(), Some("3"));
        assert_eq!(text(changed, "/slide[1]/table[1]/tr[2]/tc[2]"), "");
        if kind == "tr" {
            assert_eq!(text(changed, visible), other.1);
        } else {
            assert_eq!(prop(changed, visible, other.0).as_deref(), Some(other.1));
            assert_eq!(text(changed, "/slide[1]/table[1]/tr[1]/tc[2]"), "");
        }
    }
}

fn marked(attrs: [&str; 4]) -> File {
    let mut package = litchi_opc::OpcPackage::from_bytes(&fixture(), Default::default()).unwrap();
    let part = package
        .get_part_mut(&litchi_opc::PackURI::new("/ppt/slides/slide1.xml").unwrap())
        .unwrap();
    let mut xml = String::from_utf8(part.blob().to_vec()).unwrap();
    for a in attrs {
        xml = xml.replacen("<a:tc>", &format!("<a:tc {a}>"), 1);
    }
    part.set_blob(xml.into_bytes());
    let mut out = Vec::new();
    package.write_to(std::io::Cursor::new(&mut out)).unwrap();
    open(&out, false)
}

const FIRST: &str = "/slide[1]/table[1]/tr[1]/tc[1]";
const ANCHOR: &str = r#"gridSpan="2" rowSpan="2""#;
const BOTH: &str = r#"hMerge="1" vMerge="1""#;

fn insert(kind: &'static str) -> litchi_ops::NewNode<'static> {
    litchi_ops::NewNode::wire(kind).at(litchi_ops::Placement::Position(litchi_core::Position::new(
        1,
    )))
}

#[test]
fn contradictory_cells_refuse_grid_edits_without_partial_changes() {
    for data in [
        [ANCHOR, r#"hMerge="1""#, r#"vMerge="1""#, r#"hMerge="1""#],
        [
            r#"gridSpan="2""#,
            r#"hMerge="1" rowSpan="2""#,
            "",
            r#"vMerge="1""#,
        ],
        [ANCHOR, r#"hMerge="1" rowSpan="3""#, r#"vMerge="1""#, BOTH],
    ] {
        let file = marked(data);
        let before = file.to_bytes().unwrap();
        for axis in ["tr", "col"] {
            let error = file.add(TABLE, insert(axis)).unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedType, "{error}");
            let error = file
                .remove(format!("{TABLE}/{axis}[1]").as_str())
                .unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedType, "{error}");
        }
        let error = file
            .set(FIRST, props! {Key::wire("gridSpan")=>1})
            .unwrap_err();
        assert_eq!(error.property_wire(), Some("gridSpan"));
        assert!(file.to_bytes().unwrap() == before);
    }
}

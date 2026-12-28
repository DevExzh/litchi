//! Grid edits across merged cells.
use super::{Code, TABLE, fixture, open, prop, props, text};
use litchi_ops::{
    BatchItem, Key, Props,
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

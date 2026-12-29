//! Explicit positions count the full drawing stack, paths count one kind.
use super::{drawing, group, page, replays_as, tree};
use crate::{FLAT, check, pictures::PNG, presentations, xml};
use litchi_ops::{
    BatchItem, BatchMode, Code, ItemResult, Key, NewNode, Placement, Props,
    batch::{Options, Unsupported},
};

const SLIDE: &str = "/slide[2]";
const A: &str = "/slide[2]/shape[@name=A]";

fn add(kind: &'static str, name: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some(SLIDE.into());
    item.kind = Some(kind.into());
    item.props = Some(Props::from_wire([
        ("name", name),
        ("width", "2cm"),
        ("height", "1cm"),
    ]));
    item
}

#[test]
fn anchors_follow_the_current_stack_and_the_result_names_the_inserted_drawing() {
    let deck = page(&format!(
        "{}{}",
        drawing("A", Some(7)).replace("x=\"1cm\"", "x=\"8cm\""),
        drawing("B", Some(2))
    ));
    let mut shape = add("shape", "X");
    shape.before = Some(A.into());
    shape
        .props
        .as_mut()
        .unwrap()
        .push(Key::wire("link"), "https://example.org/");
    let mut arrow = add("connector", "Line");
    arrow.index = Some(0);
    arrow.props = Some(Props::from_wire([
        ("name", "Line"),
        ("from", A),
        ("to", "/slide[2]/shape[@name=B]"),
    ]));
    let mut middle = add("shape", "Y");
    middle.after = Some("/slide[2]/connector[1]".into());
    let items = [shape, arrow, middle];
    let first = deck.apply(&items[0]).unwrap();
    assert_eq!(tree(first.file()), "B,X,A");
    assert_eq!(
        first.value().path.as_ref().unwrap().to_string(),
        "/slide[2]/shape[2]"
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = deck.batch(&items, mode).unwrap();
        assert_eq!(tree(result.file()), "Line,Y,B,X,A");
        check(
            result.file(),
            "/slide[2]/shape[3]",
            "link",
            "https://example.org/",
        );
        let raw = xml(result.file());
        let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
        for (key, shape) in [("from", 4), ("to", 2)] {
            let id = scene.pages()[1].objects()[shape].id().unwrap();
            check(result.file(), "/slide[2]/connector[1]", key, id);
        }
        replays_as(result.file(), "Line,Y,B,X,A");
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            deck.to_bytes().unwrap()
        );
    }
}

#[test]
fn a_picture_keeps_its_own_style_and_ordinal_in_both_containers() {
    let body = format!(
        r#"<d:frame d:name="old"><d:image xlink:href="Pictures/a.png"/></d:frame>{}"#,
        drawing("A", None)
    );
    let source = FLAT.replace("<p:notes>", &format!("{body}<p:notes>"));
    for deck in presentations(&source) {
        let edit = deck
            .edit(|tx| {
                tx.add(
                    "/slide[1]",
                    NewNode::wire("picture")
                        .prop(Key::wire("src"), PNG)
                        .prop(Key::wire("line"), "#123456")
                        .prop(Key::wire("name"), "new")
                        .at(Placement::before("/slide[1]/picture[1]")?),
                )
            })
            .unwrap();
        let path = "/slide[1]/picture[1]";
        assert_eq!(edit.value().to_string(), path);
        check(edit.file(), path, "line", "#123456");
        check(edit.file(), path, "name", "new");
        assert!(xml(edit.file()).contains(&body));
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            deck.to_bytes().unwrap()
        );
    }
}

#[test]
fn groups_count_surviving_siblings_and_preserve_the_members_visible_order() {
    let body = [4, 0, 3, 1, 2]
        .into_iter()
        .enumerate()
        .map(|(i, z)| drawing(&i.to_string(), Some(z)))
        .collect::<String>();
    let deck = page(&body);
    let mut first = group("G", "1,4");
    first.index = Some(1);
    let mut second = group("H", "1,4");
    second.after = Some("/slide[2]/shape[1]".into());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = deck.batch([&first, &second], mode).unwrap();
        assert_eq!(tree(edit.file()), "H(1,2),G(3,0),4");
        assert!(
            matches!(&edit.value()[1],ItemResult::Applied(a) if a.path.as_ref().unwrap().to_string()=="/slide[2]/group[1]")
        );
        replays_as(edit.file(), "H(1,2),G(3,0),4");
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            deck.to_bytes().unwrap()
        );
    }
}

#[test]
fn bad_anchors_and_conflicting_order_do_not_redirect_a_drawing() {
    let deck = page(&drawing("A", None));
    let mut item = add("shape", "X");
    for path in [
        "/slide[1]/shape[1]",
        "/slide[1]/group[1]/shape[1]",
        "/slide[2]/shape[1]/paragraph[1]",
    ] {
        item.after = Some(path.into());
        assert_eq!(deck.apply(&item).unwrap_err().code(), Code::UnsupportedType);
    }
    item.after = None;
    item.index = Some(2);
    assert_eq!(deck.apply(&item).unwrap_err().code(), Code::OutOfRange);
    for kind in ["shape", "connector"] {
        for z_first in [true, false] {
            let mut item = add(kind, "X");
            item.index = Some(0);
            let mut props = [
                ("name", "X"),
                ("width", "2cm"),
                ("height", "1cm"),
                ("ZoRdEr", "8"),
            ];
            if z_first {
                props.reverse();
            }
            item.props = Some(Props::from_wire(props));
            let mut compatible = item.clone();
            compatible.index = Some(1);
            let inserted = deck.apply(&compatible).unwrap();
            assert_eq!(tree(inserted.file()), "A,X");
            check(
                inserted.file(),
                &inserted.value().path.as_ref().unwrap().to_string(),
                "zorder",
                "8",
            );
            let err = deck.apply(&item).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedProperty);
            assert_eq!(err.property_wire(), Some("ZoRdEr"));
            let warn = Options::new().unsupported(Unsupported::Warn);
            let edit = deck.apply_with(&item, &warn).unwrap();
            assert_eq!(edit.value().warnings[0].property_wire(), Some("ZoRdEr"));
            assert_eq!(tree(edit.file()), "X,A");
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = deck.batch_with([&item], &warn.mode(mode)).unwrap();
                assert!(
                    matches!(&batch.value()[0],ItemResult::Applied(a) if a.warnings[0].property_wire()==Some("ZoRdEr"))
                );
                assert_eq!(tree(batch.file()), "X,A");
            }
        }
    }
}

#[test]
fn an_impress_table_is_an_anchor_and_keeps_its_bytes() {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/odf/odp/tdf102223.odp");
    let deck = litchi_ops::open(path).unwrap();
    let original = xml(&deck);
    let before = litchi_odp::scene::Scene::parse(&original).unwrap();
    let mut item = add("shape", "Caption");
    item.parent = Some("/slide[1]".into());
    item.before = Some("/slide[1]/table[1]".into());
    let mut same = BatchItem::new("set");
    same.path = Some("/slide[1]/shape[3]".into());
    same.props = Some(Props::from_wire([("name", "Caption")]));
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = deck.batch([&item, &same], mode).unwrap();
        let updated = xml(edit.file());
        let scene = litchi_odp::scene::Scene::parse(&updated).unwrap();
        let objects = scene.pages()[0].objects();
        assert_eq!(objects[2].name(), Some("Caption"));
        assert_eq!(
            &updated[objects[3].range()],
            &original[before.pages()[0].objects()[2].range()]
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            deck.to_bytes().unwrap()
        );
    }
}

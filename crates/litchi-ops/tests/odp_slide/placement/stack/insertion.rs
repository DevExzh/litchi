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

#[test]
fn additions_beside_the_last_link_never_inherit_it() {
    let linked = format!(
        r#"<d:a xlink:type="simple" xlink:href="https://example.org/">{}</d:a>"#,
        drawing("A", None)
    );
    let deck = page(&linked);
    let mut first = add("connector", "X");
    first.before = Some(A.into());
    let last = add("shape", "Y");
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let edit = deck.batch([&first, &last], mode).unwrap();
        assert_eq!(tree(edit.file()), "X,A,Y");
        assert!(xml(edit.file()).contains(&linked));
        check(edit.file(), A, "link", "https://example.org/");
        replays_as(edit.file(), "X,A,Y");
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
fn shared_links_move_as_whole_ranges_in_both_containers() {
    let linked = format!(
        r#"<d:a xlink:type="simple" xlink:href="https://example.org/" xml:id="link"><!-- before -->{}<!-- between -->{}<!-- after --></d:a>"#,
        drawing("A", None),
        drawing("B", None)
    );
    let body = format!("{}{}{linked}", drawing("C", None), drawing("D", None));
    let source = FLAT.replace(
        r#"<d:page d:name="Two" d:style-name="dp" d:master-page-name="Default"/>"#,
        &format!(r#"<d:page d:name="Two">{body}<p:notes/></d:page>"#),
    );
    for deck in presentations(&source) {
        let mut first = add("shape", "X");
        first.index = Some(0);
        let mut last = group("G", "1,2");
        last.after = Some("/slide[2]/shape[@name=B]".into());
        let grouped = deck.apply(last).unwrap();
        assert_eq!(tree(grouped.file()), "A,B,G(C,D)");
        assert!(xml(grouped.file()).contains(&linked));
        let mut middle = add("shape", "M");
        middle.before = Some(A.into());
        let end = add("shape", "Y");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let edit = deck.batch([&first, &middle, &end], mode).unwrap();
            assert_eq!(tree(edit.file()), "X,C,D,M,A,B,Y");
            let xml = xml(edit.file());
            assert!(xml.contains(&linked));
            assert!(xml.find("name=\"Y\"") < xml.rfind("<p:notes"));
            replays_as(edit.file(), "X,C,D,M,A,B,Y");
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
}

#[test]
fn a_placement_cannot_split_a_shared_link_even_with_warnings() {
    let body = format!(
        r#"<d:a xlink:type="simple" xlink:href="https://example.org/">{}{}</d:a>{}"#,
        drawing("A", None),
        drawing("B", None),
        drawing("C", None)
    );
    let deck = page(&body);
    let mut split = add("shape", "X");
    split.after = Some(A.into());
    let warn = Options::new().unsupported(Unsupported::Warn);
    let err = deck.apply_with(&split, &warn).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.to_string().contains("link"));
    let end = add("shape", "Y");
    assert!(
        deck.batch_with([&end, &split], &warn.mode(BatchMode::Atomic))
            .is_err()
    );
    let edit = deck
        .batch_with([&end, &split], &warn.mode(BatchMode::BestEffort))
        .unwrap();
    assert!(matches!(&edit.value()[1], ItemResult::Failed(_)));
    assert_eq!(tree(edit.file()), "A,B,C,Y");
    assert!(xml(edit.file()).contains(&body));

    // When only the property chooses the blocked gap, the other keys
    // still describe a valid addition at the end.
    let mut indexed = add("shape", "X");
    indexed
        .props
        .as_mut()
        .unwrap()
        .push(Key::wire("ZoRdEr"), "1");
    let edit = deck.apply_with(indexed, &warn).unwrap();
    assert_eq!(edit.value().warnings[0].property_wire(), Some("ZoRdEr"));
    assert_eq!(tree(edit.file()), "A,B,C,X");
}

#[test]
fn a_swap_never_hands_a_link_with_a_comment_to_the_other_drawing() {
    let link = |inner: &str| {
        format!(r#"<d:a xlink:type="simple" xlink:href="https://example.org/">{inner}</d:a>"#)
    };
    let single = link(&format!("<!--x-->{}", drawing("A", None)));
    let shared = link(&(drawing("C", None) + &drawing("D", None)));
    for rest in [drawing("B", None), drawing("B", None) + &shared] {
        let body = single.clone() + &rest;
        let deck = page(&body);
        for (left, right) in [(1, 2), (2, 1)] {
            let paths = [left, right].map(|i| format!("/slide[2]/shape[{i}]"));
            let err = deck.swap(&*paths[0], &*paths[1]).unwrap_err();
            assert_eq!(err.code(), Code::UnsupportedCapability);
            assert!(err.to_string().contains("link"));
        }
    }
    // Without the comment the link moves with its drawing, and the members
    // of one shared link still change places.
    let deck = page(&(link(&drawing("A", None)) + &drawing("B", None) + &shared));
    let edit = deck
        .swap("/slide[2]/shape[1]", "/slide[2]/shape[2]")
        .unwrap();
    assert_eq!(tree(edit.file()), "B,A,C,D");
    assert!(xml(edit.file()).contains(&link(&drawing("A", None))));
    let edit = deck
        .swap("/slide[2]/shape[3]", "/slide[2]/shape[4]")
        .unwrap();
    assert_eq!(tree(edit.file()), "A,B,D,C");
}

#[test]
fn an_indexed_link_keeps_its_children_in_paint_order() {
    let body = format!(
        r#"<d:a xlink:type="simple" xlink:href="https://example.org/">{}</d:a>{}{}"#,
        drawing("A", Some(1)) + &drawing("B", Some(0)),
        drawing("C", Some(2)),
        drawing("D", Some(3)),
    );
    let deck = page(&body);
    for (mut item, want) in [
        (add("shape", "X"), "X,B,A,C,D"),
        (group("G", "3,4"), "G(C,D),B,A"),
    ] {
        item.index = Some(0);
        let edit = deck.apply(item).unwrap();
        replays_as(edit.file(), want);
        let raw = xml(edit.file());
        let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
        let objects = scene.pages()[1].objects();
        assert_eq!(objects[1].name(), Some("A"));
        assert_eq!(objects[1].z_index(), Some("2"));
        assert_eq!(objects[2].name(), Some("B"));
        assert_eq!(objects[2].z_index(), Some("1"));
    }
}

#[test]
fn changing_one_target_cannot_redirect_a_shared_link() {
    let body = format!(
        r#"<d:a xlink:type="simple" xlink:href="https://example.org/">{}</d:a>"#,
        drawing("A", None) + &drawing("B", None),
    );
    let deck = page(&body);
    let mut item = BatchItem::new("set");
    item.path = Some(A.into());
    item.props = Some(Props::from_wire([("LiNk", "none"), ("name", "X")]));
    let warn = Options::new().unsupported(Unsupported::Warn);
    let applied = deck.apply_with(&item, &warn).unwrap();
    assert_eq!(applied.value().warnings[0].property_wire(), Some("LiNk"));
    assert_eq!(tree(applied.file()), "X,B");
    assert!(xml(applied.file()).contains(&body.replace("name=\"A\"", "name=\"X\"")));
}

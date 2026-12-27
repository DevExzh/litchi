//! Compare a page in XML order with the independently sorted visual model.
use super::*;
use litchi_ops::Placement;

#[test]
fn shuffled_groups_keep_member_links_and_connector_identity() {
    let mut seed = 53u32;
    for _ in 0..14 {
        let mut next = || {
            seed = seed.wrapping_mul(1664525).wrapping_add(1013904223);
            seed >> 16
        };
        let mut stack: Vec<_> = (0..6).map(|id| (next() % 5, id)).collect();
        let mut body = String::new();
        for &(z, id) in &stack {
            let xml = if id == 5 {
                format!(
                    r#"<d:connector d:name="C" d:z-index="{z}" d:start-shape="a0" d:end-shape="a1" svg:x1="1cm" svg:y1="1cm" svg:x2="4cm" svg:y2="3cm"/>"#
                )
            } else {
                format!(
                    r#"<d:rect d:id="a{id}" d:z-index="{z}" d:name="Box{id}" svg:x="{id}cm" svg:y="1cm" svg:width="1cm" svg:height="1cm"><office:event-listeners><p:event-listener script:event-name="dom:click" p:action="show" xlink:type="simple" xlink:href="https://example.net/{id}"/></office:event-listeners></d:rect>"#
                )
            };
            body.push_str(&xml);
        }
        stack.sort();
        let mut stack: Vec<_> = stack.iter().map(|t| t.1).collect();
        let a = (next() % 5) as usize;
        let b = (a + 1 + (next() % 4) as usize) % 5;
        let members: Vec<_> = stack
            .iter()
            .copied()
            .filter(|&n| n == a || n == b)
            .collect();
        let last = stack.iter().position(|&i| i == members[1]).unwrap();
        stack[last] = 6;
        stack.retain(|&i| i != members[0]);
        let source = FLAT.replace(
            r#"<d:page d:name="Two" d:style-name="dp" d:master-page-name="Default"/>"#,
            &format!(r#"<d:page d:name="Two">{body}</d:page>"#),
        );
        let file = presentations(&source).into_iter().next().unwrap();
        let group = file
            .add(
                "/slide[2]",
                NewNode::wire("group")
                    .prop(Key::wire("name"), "G")
                    .prop(Key::wire("shapes"), format!("{},{}", a + 1, b + 1)),
            )
            .unwrap()
            .file;
        let names = |file: &File| {
            let scene = litchi_odp::scene::Scene::parse(&xml(file)).unwrap();
            scene.pages()[1]
                .objects()
                .iter()
                .map(|o| o.name().unwrap().to_owned())
                .collect::<Vec<_>>()
        };
        let expected = |order: &[usize]| {
            order
                .iter()
                .map(|id| match *id {
                    6 => "G".to_owned(),
                    5 => "C".to_owned(),
                    _ => format!("Box{id}"),
                })
                .collect::<Vec<_>>()
        };
        assert_eq!(names(&group), expected(&stack));
        let path = "/slide[2]/group[1]";
        let moved = group.move_to(path, Placement::End).unwrap();
        stack.retain(|&i| i != 6);
        stack.push(6);
        assert_eq!(names(&moved), expected(&stack));
        for (i, id) in members.iter().enumerate() {
            check(
                &moved,
                &format!("{path}/shape[{}]", i + 1),
                "link",
                &format!("https://example.net/{id}"),
            );
        }
        let loose = moved
            .set(path, Props::from_wire([("ungroup", "true")]))
            .unwrap();
        stack.pop();
        stack.extend(members);
        assert_eq!(names(&loose), expected(&stack));
        for (pos, id) in stack.iter().filter(|&&i| i != 5).enumerate() {
            check(
                &loose,
                &format!("/slide[2]/shape[{}]", pos + 1),
                "link",
                &format!("https://example.net/{id}"),
            );
        }
        for f in [&group, &moved, &loose] {
            check(f, "/slide[2]/connector[1]", "from", "a0");
            check(f, "/slide[2]/connector[1]", "to", "a1");
        }
    }
}

#[test]
fn new_drawings_take_their_visible_slot_and_return_the_right_path() {
    let first = r#"<d:rect d:name="A" d:z-index="5"/><d:rect d:name="B" d:z-index="2"/>"#;
    let source = FLAT.replace(
        r#"<d:page d:name="Two" d:style-name="dp" d:master-page-name="Default"/>"#,
        &format!(r#"<d:page d:name="Two">{first}</d:page>"#),
    );
    for file in presentations(&source) {
        for kind in ["shape", "connector"] {
            let add = file
                .add(
                    "/slide[2]",
                    NewNode::wire(kind)
                        .with_props(Props::from_wire([
                            ("name", "X"),
                            ("zorder", "3"),
                            ("width", "4cm"),
                            ("height", "2cm"),
                        ]))
                        .unwrap(),
                )
                .unwrap();
            check(&add.file, &add.path.to_string(), "name", "X");
            let scene = litchi_odp::scene::Scene::parse(&xml(&add.file)).unwrap();
            assert_eq!(
                scene.pages()[1]
                    .objects()
                    .iter()
                    .map(|o| o.name().unwrap())
                    .collect::<Vec<_>>(),
                ["B", "X", "A"]
            );
        }
    }
}

#[test]
fn ungroup_uses_member_order_within_the_parent_stack() {
    let slide = r#"<d:page d:name="Two"><d:rect d:name="front" d:z-index="7"/><d:g><d:rect d:name="second" d:z-index="9"/><d:rect d:name="first" d:z-index="1"/></d:g><d:rect d:name="back" d:z-index="0"/></d:page>"#;
    let source = FLAT.replace(
        r#"<d:page d:name="Two" d:style-name="dp" d:master-page-name="Default"/>"#,
        slide,
    );
    for file in presentations(&source) {
        let loose = file
            .set(
                "/slide[2]/group[1]",
                Props::from_wire([("ungroup", "true")]),
            )
            .unwrap();
        let scene = litchi_odp::scene::Scene::parse(&xml(&loose)).unwrap();
        let mut order: Vec<_> = scene.pages()[1]
            .objects()
            .iter()
            .enumerate()
            .map(|(i, o)| {
                (
                    o.z_index().map_or(i, |s| s.parse().unwrap()),
                    i,
                    o.name().unwrap(),
                )
            })
            .collect();
        order.sort();
        assert_eq!(
            order
                .into_iter()
                .map(|(_, _, name)| name)
                .collect::<Vec<_>>(),
            ["back", "first", "second", "front"]
        );
    }
}

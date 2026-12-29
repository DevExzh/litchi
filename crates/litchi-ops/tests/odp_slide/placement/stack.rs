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

fn page(body: &str) -> File {
    let source = FLAT.replace(
        r#"<d:page d:name="Two" d:style-name="dp" d:master-page-name="Default"/>"#,
        &format!(r#"<d:page d:name="Two">{body}</d:page>"#),
    );
    presentations(&source).into_iter().next().unwrap()
}

fn drawing(name: &str, index: Option<i32>) -> String {
    let z = index.map_or_else(String::new, |z| format!(r#" d:z-index="{z}""#));
    format!(
        r#"<d:frame d:name="{name}"{z} svg:x="1cm" svg:y="1cm" svg:width="2cm" svg:height="1cm"><d:text-box><text:p>{name}</text:p></d:text-box></d:frame>"#
    )
}

#[test]
fn mixed_indices_follow_impress_when_moving_the_last_drawing_to_the_back() {
    for (indices, expected) in [
        ("2--", "201"),
        ("-0-", "210"),
        ("--0", "201"),
        ("-2-", "201"),
        ("100", "210"),
        ("111", "201"),
        ("110", "201"),
        ("501", "210"),
        ("aa5", "201"),
        ("03-2", "3021"),
        ("--20", "3021"),
        ("-312", "3021"),
        ("0-10", "3021"),
        ("3013", "3120"),
        ("3201", "3210"),
        ("2-0-", "3210"),
        ("-000", "3120"),
        ("a20-", "3210"),
        ("-230", "3012"),
        ("0123", "3012"),
        ("201", "210"),
        ("-0n", "210"),
    ] {
        let body: String = indices
            .chars()
            .enumerate()
            .map(|(i, c)| {
                let z = match c {
                    '-' => None,
                    'n' => Some(-2),
                    _ => Some(c.to_digit(16).unwrap() as i32),
                };
                drawing(&i.to_string(), z)
            })
            .collect();
        let file = page(&body);
        let moved = file
            .move_to(
                format!("/slide[2]/shape[{}]", indices.len()).as_str(),
                Placement::Start,
            )
            .unwrap();
        let scene = litchi_odp::scene::Scene::parse(&xml(&moved)).unwrap();
        let actual: String = scene.pages()[1]
            .objects()
            .iter()
            .map(|o| o.name().unwrap())
            .collect();
        assert_eq!(actual, expected, "{indices}");
    }
}

fn tree(file: &File) -> String {
    fn names(objects: &[litchi_odp::scene::Object]) -> String {
        objects
            .iter()
            .map(|obj| {
                let mut name = obj.name().unwrap().to_owned();
                if !obj.children().is_empty() {
                    name.push_str(&format!("({})", names(obj.children())));
                }
                name
            })
            .collect::<Vec<_>>()
            .join(",")
    }
    let reopened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    let scene = litchi_odp::scene::Scene::parse(&xml(&reopened)).unwrap();
    names(scene.pages()[1].objects())
}

fn group(name: &'static str, shapes: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/slide[2]".into());
    item.kind = Some("group".into());
    item.props = Some(Props::from_wire([("shapes", shapes), ("name", name)]));
    item
}

#[test]
fn grouping_indexed_siblings_is_independent_of_failed_neighbors() {
    let body: String = [3, 2, 0, 1]
        .into_iter()
        .enumerate()
        .map(|(i, z)| drawing(&i.to_string(), Some(z)))
        .collect();
    let deck = page(&body);
    let p = group("P", "3,4");
    let q = group("Q", "1,2");
    let mut meta = BatchItem::new("meta");
    meta.dump_version = Some(2);
    let first = deck.apply(p.clone()).unwrap();
    let single = first.file().apply(q.clone()).unwrap();
    let expected = "Q(P(2,3),1),0";
    assert_eq!(tree(single.file()), expected);
    for between in [
        None,
        Some(group("junk", "1,1")),
        Some(set("/slide[2]/shape[9]", &[("name", "bad")])),
    ] {
        let mut items = vec![meta.clone(), p.clone()];
        items.extend(between);
        items.push(q.clone());
        for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
            let result = deck.batch(&items, mode);
            if items.len() == 4 && mode == BatchMode::Atomic {
                assert_eq!(result.err().unwrap().item(), Some(2));
                continue;
            }
            let commit = result.unwrap();
            if items.len() == 4 {
                assert!(
                    matches!(&commit.value()[2],litchi_ops::ItemResult::Failed(e) if e.item()==Some(2))
                );
            }
            assert_eq!(tree(commit.file()), expected);
        }
    }
}

#[test]
fn nested_promotions_use_the_containing_group_and_clear_old_indices() {
    let other = r#"<d:g d:name="keep"><d:rect d:name="K" d:z-index="007"/></d:g>"#;
    let inner = format!(
        r#"<d:g d:name="H">{}{}</d:g>"#,
        drawing("A", Some(5)),
        drawing("B", Some(6))
    );
    let body = format!(
        r#"<d:g d:name="G" d:z-index="7">{}{}{} </d:g>{other}"#,
        drawing("L", Some(0)),
        inner,
        drawing("R", Some(2))
    );
    let doc = page(&body);
    let path = "/slide[2]/group[1]/group[1]";
    let result = doc
        .edit(|tx| tx.set(path, Props::from_wire([("ungroup", "true")])))
        .unwrap();
    assert_eq!(tree(result.file()), "G(L,A,B,R),keep(K)");
    let raw = xml(result.file());
    assert!(raw.contains(other));
    assert!(raw.contains(r#"<d:g d:name="G" d:z-index="7">"#));
    assert_eq!(raw.matches("d:z-index=").count(), 2);
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        doc.to_bytes().unwrap()
    );
}

#[test]
fn a_group_index_is_local_to_the_parent_that_is_dissolved() {
    let frames = format!(
        r#"<d:g d:name="outer"><d:g d:name="inner" d:z-index="2">{}{}</d:g>{}{}</d:g>"#,
        drawing("A", Some(4)),
        drawing("B", Some(3)),
        drawing("C", Some(0)),
        drawing("D", Some(1))
    );
    let file = page(&frames);
    let loose = file
        .set(
            "/slide[2]/group[1]/group[1]",
            Props::from_wire([("ungroup", "true")]),
        )
        .unwrap();
    assert_eq!(tree(&loose), "outer(C,D,B,A)");
    assert!(!xml(&loose).contains("z-index="));
}

fn replays_as(file: &File, expected: &str) {
    let dump = file.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let commit = blank.batch(dump.items(), mode).unwrap();
        assert!(
            !commit
                .value()
                .iter()
                .any(|item| matches!(item, litchi_ops::ItemResult::Failed(_)))
        );
        assert_eq!(tree(commit.file()), expected, "{mode:?}");
    }
}

#[test]
fn replay_keeps_indices_local_to_sibling_and_nested_groups() {
    let g = format!(
        r#"<d:g d:name="G">{}{}</d:g>"#,
        drawing("A", Some(1)),
        drawing("B", Some(2))
    );
    let h = format!(
        r#"<d:g d:name="H">{}{}</d:g>"#,
        drawing("C", Some(0)),
        drawing("D", Some(1))
    );
    replays_as(&page(&format!("{g}{h}")), "G(A,B),H(C,D)");
    let source = format!(
        r#"<d:g d:name="outer" d:z-index="4">{}{}{} </d:g>{}"#,
        g,
        drawing("E", Some(0)),
        h,
        drawing("F", Some(0))
    );
    replays_as(&page(&source), "F,outer(E,G(A,B),H(C,D))");
}

#[test]
fn forward_connector_replay_resolves_the_emitted_members_before_grouping() {
    let target = drawing("target", Some(0)).replace("<d:frame ", r#"<d:frame d:id="a" "#);
    let line = r#"<d:connector d:name="arrow" d:start-shape="a" d:start-glue-point="1" svg:x1="3cm" svg:y1="1.5cm" svg:x2="5cm" svg:y2="2cm"/>"#;
    let source = format!(
        r#"{line}<d:g d:name="G">{}{target}</d:g>"#,
        drawing("B", Some(1))
    );
    let file = page(&source);
    replays_as(&file, "arrow,G(target,B)");
    let dump = file.dump().unwrap();
    let replay = litchi_ops::create(litchi_core::FileFormat::Odp)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let raw = xml(replay.file());
    let scene = litchi_odp::scene::Scene::parse(&raw).unwrap();
    let objects = scene.pages()[1].objects();
    let id = objects[1].children()[0].id().unwrap();
    assert_eq!(
        scene.connector_routing(&raw, &objects[0]).targets[0].as_deref(),
        Some(id)
    );
}

#[path = "stack/insertion.rs"]
mod insertion;
#[path = "stack/trees.rs"]
mod trees;

#[test]
fn opaque_links_do_not_block_unrelated_edits_or_rewrite_the_stack() {
    for markup in ["<!-- producer -->", "\n<!-- one --> <!-- two -->\n"] {
        let link = format!(
            r#"<d:a xlink:href="https://example.net/" xlink:type="simple">{markup}{}</d:a>"#,
            drawing("A", Some(1))
        );
        let pair = format!("{link}{}", drawing("B", Some(0)));
        let body = format!("{pair}{}", drawing("C", Some(2)));
        let original = page(&body);
        let bytes = xml(&original);
        let removed = original
            .remove("/slide[2]/shape[3]")
            .unwrap_or_else(|e| panic!("{markup} {e}"));
        assert_eq!(xml(&removed), bytes.replace(&body, &pair));
        for kind in ["shape", "connector", "picture"] {
            let mut node = NewNode::wire(kind)
                .prop(Key::wire("name"), "X")
                .prop(Key::wire("width"), "2cm")
                .prop(Key::wire("height"), "1cm");
            if kind == "picture" {
                node = node.prop(Key::wire("src"), crate::pictures::PNG);
            }
            let added = original.add("/slide[2]", node).unwrap();
            assert!(xml(&added.file).contains(&body));
            check(&added.file, &added.path.to_string(), "name", "X");
        }
        let moved = original
            .move_to("/slide[2]/shape[2]", Placement::End)
            .unwrap();
        assert_eq!(
            xml(&moved),
            bytes.replace(
                &body,
                &format!("{link}{}{}", drawing("C", Some(2)), drawing("B", Some(0)))
            )
        );
        let swapped = original
            .swap("/slide[2]/shape[2]", "/slide[2]/shape[3]")
            .unwrap();
        assert_eq!(xml(&swapped), xml(&moved));
    }
}

#[test]
fn an_unindexed_sibling_group_keeps_its_original_tag() {
    let tag = "<d:g   d:name = 'Keep'   ><d:rect d:name='inner'/></d:g>";
    let file = page(&format!(
        "{}{tag}{}",
        drawing("A", Some(3)),
        drawing("B", Some(0))
    ));
    let moved = file
        .move_to("/slide[2]/shape[1]", Placement::Start)
        .unwrap();
    assert!(xml(&moved).contains(tag));
    let appended = file
        .add(
            "/slide[2]",
            NewNode::wire("shape")
                .prop(Key::wire("width"), "1cm")
                .prop(Key::wire("height"), "1cm"),
        )
        .unwrap();
    assert!(xml(&appended.file).contains(tag));
}

#[test]
fn appending_to_an_ordered_slide_needs_no_renumbering() {
    let body = format!("{}{}", drawing("A", Some(0)), drawing("B", Some(1)))
        .replace("d:z-index=\"1\"", "d:z-index = '001'");
    let file = page(&body);
    let result = file
        .add(
            "/slide[2]",
            NewNode::wire("shape")
                .prop(Key::wire("width"), "2cm")
                .prop(Key::wire("height"), "2cm"),
        )
        .unwrap();
    assert!(xml(&result.file).contains(&body));
}

#[test]
fn move_and_swap_choose_link_ranges_together() {
    let a = drawing("A", None);
    let b = drawing("B", None);
    let c = drawing("C", Some(2));
    let path = "/slide[2]/shape[1]";
    let other = "/slide[2]/shape[2]";
    for left in ["<!-- producer -->", "", "bare"] {
        for right in ["<!-- producer -->", "", "bare"] {
            let wrap = |id: &str, gap: &str, drawing: &str| {
                if gap == "bare" {
                    drawing.to_owned()
                } else {
                    format!(
                        r#"<d:a xlink:href="https://example.net/{id}" xlink:type="simple">{gap}{drawing}</d:a>"#
                    )
                }
            };
            let first = wrap("left", left, &a);
            let second = wrap("right", right, &b);
            let pair = format!("{first}{second}");
            let file = page(&format!("{pair}{c}"));
            let opaque = left.starts_with('<') || right.starts_with('<');
            let expected = if opaque {
                format!("{}{}", wrap("left", left, &b), wrap("right", right, &a))
            } else {
                format!("{second}{first}")
            };
            let result = file.edit(|tx| tx.swap(path, other)).unwrap();
            assert!(xml(result.file()).contains(&expected), "{left:?} {right:?}");
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(result.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                file.to_bytes().unwrap()
            );
            for (source, destination) in [
                (path, Placement::after(other).unwrap()),
                (other, Placement::before(path).unwrap()),
            ] {
                let moved = file.move_to(source, destination);
                if opaque {
                    // Native movement cannot leave an empty link or insert a second child.
                    assert!(moved.is_err());
                } else {
                    let moved = moved.unwrap();
                    let raw = xml(&moved);
                    assert!(raw.find("name=\"B\"") < raw.find("name=\"A\""));
                }
            }
            let removed = file.remove("/slide[2]/shape[3]").unwrap();
            assert!(xml(&removed).contains(&pair));
            let added = file
                .add(
                    "/slide[2]",
                    NewNode::wire("shape")
                        .prop(Key::wire("width"), "2cm")
                        .prop(Key::wire("height"), "1cm"),
                )
                .unwrap();
            assert!(xml(&added.file).contains(&pair));
            let grouped = file.apply(group("G", "1,2"));
            assert_eq!(grouped.is_ok(), left == "bare" && right == "bare");
        }
    }
}

#[test]
fn grouping_bare_drawings_leaves_opaque_neighboring_links_in_place() {
    let links = format!(
        r#"<d:a xlink:href="https://example.net/" xlink:type="simple"><!-- a -->{}</d:a><d:a xlink:href="https://example.org/" xlink:type="simple">{}</d:a>"#,
        drawing("A", Some(1)),
        drawing("B", Some(0))
    );
    let file = page(&format!(
        "{links}{}{}",
        drawing("C", None),
        drawing("D", None)
    ));
    let edited = file.apply(group("G", "3,4")).unwrap();
    assert!(xml(edited.file()).contains(&links));
    assert_eq!(tree(edited.file()), "A,B,G(C,D)");
}

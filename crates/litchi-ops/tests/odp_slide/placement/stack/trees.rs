//! Model a drawing list by inserting sorted indexed entries between the
//! unindexed ones. Names are unique, including at different nesting depths.
use super::*;

fn positions(z: &[Option<i32>]) -> Vec<usize> {
    let mut list = Vec::new();
    let mut indexed = Vec::new();
    for (i, &value) in z.iter().enumerate() {
        match value {
            Some(n) if n >= 0 => indexed.push((n as usize, i)),
            _ => list.push(i),
        }
    }
    if indexed.is_sorted() && indexed.iter().all(|(n, _)| *n >= list.len()) {
        return (0..z.len()).collect();
    }
    indexed.sort();
    let mut next = 0;
    for (z, id) in indexed {
        let at = z.max(next).min(list.len());
        list.insert(at, id);
        next = at + 1;
    }
    list
}

fn visible(file: &File) -> String {
    fn list(objects: &[litchi_odp::scene::Object]) -> String {
        let z: Vec<_> = objects
            .iter()
            .map(|o| o.z_index().map(|n| n.parse().unwrap()))
            .collect();
        positions(&z)
            .into_iter()
            .map(|i| {
                let obj = &objects[i];
                let name = obj.name().unwrap();
                if obj.children().is_empty() {
                    name.to_owned()
                } else {
                    format!("{name}({})", list(obj.children()))
                }
            })
            .collect::<Vec<_>>()
            .join(",")
    }
    let reopened = litchi_ops::open_bytes(file.to_bytes().unwrap()).unwrap();
    list(
        litchi_odp::scene::Scene::parse(&xml(&reopened))
            .unwrap()
            .pages()[1]
            .objects(),
    )
}

struct Deck {
    seed: u32,
    counter: usize,
}

impl Deck {
    fn pick(&mut self, n: usize) -> usize {
        self.seed = self.seed.wrapping_mul(1664525).wrapping_add(1013904223);
        (self.seed >> 16) as usize % n
    }

    fn list(&mut self, depth: usize) -> (String, Vec<String>, Vec<usize>) {
        let count = if depth == 0 { 4 } else { 2 + self.pick(2) };
        let mut source = String::new();
        let mut children = Vec::new();
        let mut indices = Vec::new();
        for i in 0..count {
            self.counter += 1;
            let name = format!("N{}", self.counter);
            let z = [None, None, Some(-2), Some(0), Some(1), Some(1), Some(4)][self.pick(7)];
            indices.push(z);
            if depth < 3 && (i == 0 || self.pick(4) == 0) {
                let (inner, names, order) = self.list(depth + 1);
                let z = z.map_or_else(String::new, |v| format!(r#" d:z-index="{v}""#));
                source.push_str(&format!(r#"<d:g d:name="{name}"{z}>{inner}</d:g>"#));
                let members: Vec<_> = order.iter().map(|&i| names[i].as_str()).collect();
                children.push(format!("{name}({})", members.join(",")));
            } else {
                source.push_str(&drawing(&name, z));
                children.push(name);
            }
        }
        (source, children, positions(&indices))
    }
}

#[test]
fn random_parent_orders_and_members_survive_grouping_and_replay() {
    let mut generator = Deck {
        seed: 119,
        counter: 0,
    };
    for _ in 0..20 {
        let (body, names, order) = generator.list(0);
        let source = page(&body);
        let mut expected: Vec<_> = order.iter().map(|&i| names[i].clone()).collect();
        replays_as(&source, &expected.join(","));
        let mut meta = BatchItem::new("meta");
        meta.dump_version = Some(2);
        let p = group("P", "3,4");
        let q = group("Q", "1,2");
        let mut slots = order
            .iter()
            .enumerate()
            .filter_map(|(i, &n)| (n >= 2).then_some(i));
        let left = slots.next().unwrap();
        let right = slots.next().unwrap();
        expected[right] = format!("P({},{})", expected[left], expected[right]);
        expected.remove(left);
        let single = source.apply(p.clone()).unwrap();
        assert_eq!(visible(single.file()), expected.join(","));
        let one = single.file().apply(q.clone()).unwrap();
        expected[1] = format!("Q({},{})", expected[0], expected[1]);
        expected.remove(0);
        assert_eq!(visible(one.file()), expected.join(","));
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let mut batch = vec![meta.clone(), p.clone(), q.clone()];
            let result = source.batch(&batch, mode).unwrap();
            assert_eq!(visible(result.file()), expected.join(","));
            batch.insert(2, group("bad", "1,1"));
            match source.batch(&batch, mode) {
                Ok(c) => {
                    assert_eq!(mode, BatchMode::BestEffort);
                    assert_eq!(visible(c.file()), expected.join(","));
                },
                Err(e) => {
                    assert_eq!(mode, BatchMode::Atomic);
                    assert_eq!(e.item(), Some(2));
                },
            }
        }
        replays_as(one.file(), &expected.join(","));
    }
}

#[test]
fn inserting_at_the_back_retains_the_visible_sibling_order() {
    let source = page(&format!(
        "{}{}{}",
        drawing("A", Some(2)),
        drawing("B", None),
        drawing("C", None)
    ));
    for kind in ["shape", "connector"] {
        let added = source
            .add(
                "/slide[2]",
                NewNode::wire(kind)
                    .with_props(Props::from_wire([
                        ("name", "X"),
                        ("zorder", "0"),
                        ("width", "2cm"),
                        ("height", "1cm"),
                    ]))
                    .unwrap(),
            )
            .unwrap();
        assert_eq!(visible(&added.file), "X,A,B,C");
        assert_eq!(tree(&added.file), "X,A,B,C");
        check(&added.file, &added.path.to_string(), "name", "X");
    }
}

#[test]
fn removing_an_indexed_sibling_leaves_the_others_in_visible_order() {
    let file = page(&format!(
        "{}{}{}{}",
        drawing("A", Some(0)),
        drawing("B", Some(1)),
        drawing("C", None),
        drawing("D", None)
    ));
    let result = file.remove("/slide[2]/shape[1]").unwrap();
    assert_eq!(visible(&result), "B,C,D");
}

#[test]
fn swapping_indexed_group_members_moves_their_visible_slots() {
    let file = page(&format!(
        r#"<d:g d:name="G">{}{}{}</d:g>"#,
        drawing("A", Some(2)),
        drawing("B", Some(0)),
        drawing("C", Some(1))
    ));
    let result = file
        .swap("/slide[2]/group[1]/shape[1]", "/slide[2]/group[1]/shape[2]")
        .unwrap();
    assert_eq!(visible(&result), "G(A,C,B)");
}

#[test]
fn appending_a_picture_does_not_displace_a_mixed_stack() {
    let file = page(&format!(
        "{}{}{}",
        drawing("A", Some(2)),
        drawing("B", None),
        drawing("C", None)
    ));
    let added = file
        .add(
            "/slide[2]",
            NewNode::wire("picture")
                .prop(Key::wire("name"), "X")
                .prop(Key::wire("src"), crate::pictures::PNG),
        )
        .unwrap();
    assert_eq!(visible(&added.file), "A,B,C,X");
}

#[test]
fn omitted_drawings_do_not_reassign_the_survivors_to_old_slots() {
    let file = page(&format!(
        r#"<d:rect d:name="no bounds" d:z-index="0"/>{}{}{}"#,
        drawing("A", Some(1)),
        drawing("B", None),
        drawing("C", None)
    ));
    let dump = file.dump().unwrap();
    let blank = litchi_ops::create(litchi_core::FileFormat::Odp).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = blank.batch(dump.items(), mode).unwrap();
        assert_eq!(visible(replay.file()), "A,B,C");
    }
}

fn insertion(kind: &'static str, indexed: bool) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/slide[2]".into());
    item.kind = Some(kind.into());
    let mut props = Props::from_wire([("name", "X"), ("width", "2cm"), ("height", "1cm")]);
    if kind == "picture" {
        props.push(Key::wire("src"), crate::pictures::PNG);
    }
    if indexed {
        props.push(Key::wire("zorder"), 0);
    }
    item.props = Some(props);
    item
}

#[test]
fn intervening_insertions_use_the_same_slots_in_every_batch_mode() {
    let mut generator = Deck {
        seed: 213,
        counter: 0,
    };
    let mut meta = BatchItem::new("meta");
    meta.dump_version = Some(2);
    for _ in 0..6 {
        let (body, names, order) = generator.list(0);
        let source = page(&body);
        let mut first: Vec<_> = order.iter().map(|&i| names[i].clone()).collect();
        let mut slots = order
            .iter()
            .enumerate()
            .filter_map(|(i, &n)| (n >= 2).then_some(i));
        let left = slots.next().unwrap();
        let right = slots.next().unwrap();
        first[right] = format!("P({},{})", first[left], first[right]);
        first.remove(left);
        for kind in ["shape", "connector", "picture"] {
            for indexed in [false, true] {
                let ops = [
                    group("P", "3,4"),
                    insertion(kind, indexed),
                    group("Q", "1,2"),
                ];
                let mut expected = first.clone();
                expected.insert(if indexed { 0 } else { first.len() }, "X".into());
                expected[1] = format!("Q({},{})", expected[0], expected[1]);
                expected.remove(0);
                let expected = expected.join(",");
                let single = source.apply(ops[0].clone()).unwrap();
                let second = single.file().apply(ops[1].clone());
                // Picture placement via zorder is read-only on the existing API.
                let unsupported = kind == "picture" && indexed;
                if unsupported {
                    assert_eq!(second.err().unwrap().property_wire(), Some("zorder"));
                } else {
                    assert_eq!(
                        visible(second.unwrap().file().apply(ops[2].clone()).unwrap().file()),
                        expected
                    );
                }
                for versioned in [false, true] {
                    let mut items = Vec::from(ops.clone());
                    if versioned {
                        items.insert(0, meta.clone());
                    }
                    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                        let result = source.batch(&items, mode);
                        if unsupported && mode == BatchMode::Atomic {
                            assert_eq!(result.err().unwrap().property_wire(), Some("zorder"));
                            continue;
                        }
                        let want = if unsupported {
                            format!("Q({},{}),{}", first[0], first[1], first[2])
                        } else {
                            expected.clone()
                        };
                        assert_eq!(
                            visible(result.unwrap().file()),
                            want,
                            "{kind} {indexed} {versioned} {mode:?}"
                        );
                        let mut bad = items.clone();
                        bad.insert(items.len() - 1, group("bad", "1,1"));
                        if mode == BatchMode::BestEffort {
                            assert_eq!(visible(source.batch(&bad, mode).unwrap().file()), want);
                        } else {
                            assert_eq!(
                                source.batch(&bad, mode).err().unwrap().item(),
                                Some(items.len() - 1)
                            );
                        }
                    }
                }
            }
        }
    }
}

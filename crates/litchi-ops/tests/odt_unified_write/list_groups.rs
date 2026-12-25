use super::{FileFormat, prop, props, regressions::document};
use litchi_ops::{BatchItem, BatchMode, Key, Props};

/// The list of each item, after checking that only its first item names it.
fn groups(xml: &str) -> Vec<&str> {
    let mut out = Vec::new();
    for tag in xml.split("<text:list ").skip(1) {
        let tag = tag.split('>').next().unwrap();
        let Some(at) = tag.find("litchiList") else {
            continue;
        };
        let id = tag[at..].split('"').next().unwrap();
        assert!(!tag.ends_with('/'), "{tag}");
        assert_eq!(tag.contains("xml:id="), !out.contains(&id), "{tag}");
        assert_ne!(tag.contains("xml:id="), tag.contains("continue-list="));
        out.push(id);
    }
    out
}

fn add(kind: &'static str, level: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("paragraph".into());
    item.props = Some(Props::from_wire([
        ("text", "item"),
        ("listStyle", kind),
        ("numLevel", level),
    ]));
    item
}

#[test]
fn mixed_appends_match_sequential_edits_and_replay() {
    for (sequence, expected) in [
        ("bnn", "122"),
        ("xnn", "122"),
        ("nnxn", "1121"),
        ("nnxxn", "11221"),
        ("nnbn", "1123"),
    ] {
        let items: Vec<_> = sequence
            .chars()
            .map(|c| match c {
                'n' => add("ordered", "0"),
                'b' => add("bullet", "0"),
                _ => add("bullet", "1"),
            })
            .collect();
        let blank = document("", "");
        let joined = blank.batch(&items, BatchMode::Atomic).unwrap();
        let mut single = blank.clone();
        for item in &items {
            single = single.apply(item).unwrap().file().clone();
        }
        let bytes = joined.file().to_bytes().unwrap();
        assert_eq!(bytes, single.to_bytes().unwrap(), "{sequence}");
        let xml = String::from_utf8(bytes).unwrap();
        let ids = groups(&xml);
        assert_eq!(ids.len(), expected.len());
        for (i, id) in ids.iter().enumerate() {
            assert_eq!(
                id.strip_prefix("litchiList").unwrap(),
                &expected[i..=i],
                "{sequence}"
            );
        }
        let dump = joined.file().dump().unwrap();
        assert!(
            !dump
                .warnings()
                .iter()
                .any(|w| w.property_wire() == Some("listStyle"))
        );
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        assert_eq!(
            groups(&String::from_utf8(replay.file().to_bytes().unwrap()).unwrap()),
            ids
        );
        assert_eq!(
            joined
                .patch()
                .inverse()
                .apply(joined.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            blank.to_bytes().unwrap()
        );
    }
}

#[test]
fn changing_kind_reuses_the_right_group_and_clearing_does_not_grow_anchors() {
    let mut file = document(
        "",
        "<text:p>A</text:p><text:p>B</text:p><text:p>C</text:p><text:p>D</text:p>",
    );
    for _ in 0..6 {
        for v in ["ordered", "none"] {
            file = file
                .set("/body/p[1]", props! {Key::wire("listStyle")=>v})
                .unwrap();
        }
    }
    assert!(
        String::from_utf8(file.to_bytes().unwrap())
            .unwrap()
            .matches("<text:list xml:id")
            .count()
            <= 1
    );
    let file = file
        .set(
            litchi_ops::QueryArg::parse("/body/p").unwrap(),
            props! {Key::wire("listStyle")=>"ordered"},
        )
        .unwrap();
    let inserted = file
        .add(
            "/body",
            litchi_ops::NewNode::wire("paragraph")
                .prop(Key::wire("listStyle"), "bullet")
                .at(litchi_ops::Placement::before("/body/p[2]").unwrap()),
        )
        .unwrap();
    let xml = String::from_utf8(inserted.file.to_bytes().unwrap()).unwrap();
    let ids = groups(&xml);
    assert_ne!(ids[0], ids[1]);
    assert_eq!(ids[0], ids[2]);
    let edit = file
        .edit(|tx| {
            tx.set("/body/p[2]", props! {Key::wire("listStyle")=>"bullet"})?;
            tx.set("/body/p[3]", props! {Key::wire("listStyle")=>"bullet"})?;
            Ok(())
        })
        .unwrap();
    let xml = String::from_utf8(edit.file().to_bytes().unwrap()).unwrap();
    let ids = groups(&xml);
    assert_eq!(ids[0], ids[3]);
    assert_eq!(ids[1], ids[2]);
    assert_ne!(ids[0], ids[1]);
    let back = edit
        .file()
        .set("/body/p[2]", props! {Key::wire("listStyle")=>"ordered"})
        .unwrap();
    let xml = String::from_utf8(back.to_bytes().unwrap()).unwrap();
    assert_eq!(groups(&xml)[0], groups(&xml)[1]);
}

const STYLE: &str = r#"<text:list-style style:name="N"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style>"#;

#[test]
fn warn_only_for_links_that_cannot_be_replayed() {
    let first = r#"<text:list text:style-name="N" xml:id="first"><text:list-item><text:p>A</text:p></text:list-item></text:list>"#;
    let other = r#"<text:list text:style-name="N" xml:id="other"><text:list-item><text:p>B</text:p></text:list-item></text:list>"#;
    let next = r#"<text:list text:style-name="N" text:continue-list="first"><text:list-item><text:p>C</text:p></text:list-item></text:list>"#;
    for (middle, count) in [("", 0), (other, 1), ("<text:p>gap</text:p>", 1)] {
        let file = document(STYLE, &format!("{first}{middle}{next}{next}"));
        let dump = file.dump().unwrap();
        let warnings: Vec<_> = dump
            .warnings()
            .iter()
            .filter(|e| e.property_wire() == Some("listStyle"))
            .collect();
        assert_eq!(warnings.len(), count);
        assert!(warnings.iter().all(|w| w.message().contains("restart")));
        litchi_ops::create(FileFormat::Odt)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
    }
}

#[test]
fn numbered_paragraph_ids_and_style_seeds_survive_dump() {
    let wrapper = |id| {
        format!(
            r#"<text:numbered-paragraph text:list-id="{id}" text:style-name="N"><text:p>text</text:p></text:numbered-paragraph>"#
        )
    };
    let body = ["A", "A", "B", "A"].map(wrapper).concat();
    let file = document(STYLE, &body);
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|e| e.property_wire() == Some("listStyle"))
            .count(),
        1
    );
    let replay = litchi_ops::create(FileFormat::Odt)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(
        prop(replay.file(), "/body/p[3]", "start").as_deref(),
        Some("1")
    );
    let seeded = document(
        &STYLE.replace("text:level=", r#"text:start-value="5" text:level="#),
        &body,
    );
    assert_eq!(prop(&seeded, "/body/p[1]", "start").as_deref(), Some("5"));
    assert_eq!(prop(&seeded, "/body/p[2]", "start"), None);
}

#[test]
fn identities_precede_moves_and_swaps_and_survive_section_deletion() {
    use litchi_ops::Placement;
    let file = document(
        "",
        r#"<text:section text:name="s"><text:p>inside</text:p></text:section><text:p>first</text:p><text:p>gap</text:p><text:p>second</text:p>"#,
    );
    let mut added = file.clone();
    for p in ["/body/section[1]/p[1]", "/body/p[1]", "/body/p[3]"] {
        added = added
            .set(p, props! {Key::wire("listStyle")=>"ordered"})
            .unwrap();
    }
    let swapped = added.swap("/body/p[1]", "/body/p[3]").unwrap();
    let moved = swapped
        .move_to("/body/section[1]/p[1]", Placement::inside("/body").unwrap())
        .unwrap();
    let edited = moved.remove("/body/section[1]").unwrap();
    let xml = String::from_utf8(edited.to_bytes().unwrap()).unwrap();
    assert_eq!(groups(&xml).len(), 3);
    let plain = added
        .add(
            "/body",
            litchi_ops::NewNode::wire("paragraph").at(Placement::Start),
        )
        .unwrap();
    assert!(
        !plain
            .file
            .dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|e| e.property_wire() == Some("listStyle"))
    );
}

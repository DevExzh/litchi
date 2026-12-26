//! Slides that are added hidden, alone and in groups.

use super::{BatchItem, BatchMode, File, SAMPLE, eager, fixture};
use litchi_ops::{Key, NewNode, Placement, Props};

/// The `hidden` property of every slide, in order.
fn states(file: &File) -> Vec<Option<String>> {
    file.query("slide")
        .unwrap()
        .map(|node| {
            let node = node.unwrap();
            let view = node.view();
            let mut format = view.format().unwrap();
            format
                .find(|property| property.key() == "hidden")
                .map(|property| property.value().to_string())
        })
        .collect()
}

#[test]
fn a_slide_can_be_added_hidden_and_shown_again() {
    let source = eager(&fixture(SAMPLE));
    let before = states(&source);
    let added = source
        .edit(|edit| {
            edit.add(
                "/",
                NewNode::wire("slide")
                    .at(Placement::Start)
                    .prop(Key::wire("title"), "Backup")
                    .prop(Key::wire("hidden"), true),
            )
        })
        .unwrap();
    let after = states(added.file());
    assert_eq!(after[0].as_deref(), Some("true"));
    assert_eq!(after[1..], before);
    assert_eq!(
        added
            .patch()
            .inverse()
            .apply(added.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
    let shown = added
        .file()
        .set("/slide[1]", Props::new().with(Key::wire("hidden"), false))
        .unwrap();
    assert_ne!(states(&shown)[0].as_deref(), Some("true"));

    // A slide is visible without the property, so `false` changes nothing.
    let plain = |props| {
        let mut item = BatchItem::new("add");
        item.parent = Some("/".into());
        item.kind = Some("slide".into());
        item.props = Some(props);
        let added = source.batch([item], BatchMode::Atomic).unwrap();
        added.file().to_bytes().unwrap()
    };
    assert_eq!(
        plain(Props::new().with(Key::wire("hidden"), false)),
        plain(Props::new())
    );
}

#[test]
fn a_group_of_slides_hides_only_the_named_ones() {
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let items: Vec<_> = (0..40)
        .map(|index| {
            let mut item = BatchItem::new("add");
            item.parent = Some("/".into());
            item.kind = Some("slide".into());
            let props = Props::new().with(Key::wire("title"), format!("Title {index}"));
            item.props = Some(props.with(Key::wire("hidden"), index % 3 == 0));
            item
        })
        .collect();
    let added = source.batch(&items, BatchMode::Atomic).unwrap();
    let reopened = eager(&added.file().to_bytes().unwrap());
    let hidden: Vec<_> = states(&reopened)
        .iter()
        .map(|state| state.as_deref() == Some("true"))
        .collect();
    let expected: Vec<_> = (0..40).map(|index| index % 3 == 0).collect();
    assert_eq!(hidden, expected);
}

#[test]
fn slide_timing_and_fill_are_written_together_without_affecting_neighbors() {
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let mut fields = [
        ("hidden", "true"),
        ("transition", "wipe"),
        ("advanceTime", "2500"),
        ("advanceClick", "false"),
        ("background", "#123456"),
    ];
    for _ in 0..2 {
        fields.reverse();
        let mut plain = BatchItem::new("add");
        plain.parent = Some("/".into());
        plain.kind = Some("slide".into());
        let mut custom = plain.clone();
        custom.props = Some(Props::from_wire(fields));
        let commit = source
            .batch([&plain, &custom, &plain], BatchMode::Atomic)
            .unwrap();
        let file = eager(&commit.file().to_bytes().unwrap());
        let path = "/slide[2]";
        let view = file.get(path).unwrap();
        for (key, value) in fields {
            let read = view
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .unwrap();
            assert_eq!(read.value().to_string(), value, "{key}");
        }
        assert_eq!(states(&file), [None, Some("true".into()), None]);
        assert!(
            file.set(path, Props::from_wire(fields))
                .unwrap()
                .to_bytes()
                .unwrap()
                == file.to_bytes().unwrap()
        );
        assert!(
            commit
                .patch()
                .inverse()
                .apply(&file)
                .unwrap()
                .to_bytes()
                .unwrap()
                == source.to_bytes().unwrap()
        );
    }
}

#[test]
fn through_black_fade_has_a_native_effect_and_keeps_its_speed() {
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    for value in ["fade-through-black-fast", "fade-thru-black-fast"] {
        let added = source
            .add(
                "/",
                NewNode::wire("slide").prop(Key::wire("transition"), value),
            )
            .unwrap();
        let slide = added.file.get("/slide[1]").unwrap();
        for (key, expected) in [("transition", "fade"), ("transitionSpeed", "fast")] {
            let property = slide
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == key)
                .unwrap();
            assert_eq!(property.value().to_string(), expected);
        }
    }
}

#[test]
fn transition_modifiers_match_in_either_order() {
    use litchi_ppt::TransitionDirection as D;
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    for (input, expected) in [
        ("cover-upleft", D::LeftUp),
        ("strips-leftup", D::LeftUp),
        ("wipe-fast-left", D::FromLeft),
        ("wipe-left-fast", D::FromLeft),
        ("push-up-slow", D::FromTop),
        ("cover-right", D::FromRight),
        ("pull-down", D::FromBottom),
        ("uncover-u", D::FromTop),
        ("wheel", D::Spokes4),
        ("clock", D::Spokes1),
        ("strips", D::RightDown),
        ("blinds", D::Horizontal),
        ("pull", D::FromRight),
        ("blinds-horiz", D::Horizontal),
        ("wheel-8", D::Spokes8),
    ] {
        let result = source
            .add(
                "/",
                NewNode::wire("slide").prop(Key::wire("transition"), input),
            )
            .unwrap_or_else(|e| panic!("{input} {e}"));
        let pkg = litchi_ppt::Package::from_bytes(&result.file.to_bytes().unwrap()).unwrap();
        let reader = pkg.presentation().unwrap();
        let slide = reader.slide_at(0).unwrap().unwrap();
        let effect = slide.transition().unwrap().unwrap();
        assert_eq!(effect.direction, expected, "{input}");
        if input.contains("fast") {
            assert_eq!(effect.speed, litchi_ppt::TransitionSpeed::Fast);
        }
    }
}

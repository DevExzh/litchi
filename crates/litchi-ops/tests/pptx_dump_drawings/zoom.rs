//! Zoom fallback pictures share the picture axis with ordinary pictures.
use super::*;

fn check_replay(file: &File, mut check: impl FnMut(&File)) {
    let items = file.dump().unwrap().into_items();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = litchi_ops::create(FileFormat::Pptx)
            .unwrap()
            .batch(&items, mode)
            .unwrap();
        assert!(
            result
                .value()
                .iter()
                .all(|v| matches!(v, litchi_ops::ItemResult::Applied(_)))
        );
        check(result.file());
    }
}

#[test]
fn zooms_and_shared_pictures_keep_their_places_on_copied_slides() {
    let mut f = group(pair());
    for name in ["Back", "Front"] {
        f = add(f, "picture", &[("src", IMAGE), ("name", name)]);
    }
    for name in ["Left", "Right"] {
        f = add(f, "zoom", &[("target", "1"), ("name", name)]);
    }
    for (pic, order) in [(1, 1), (3, 2), (4, 4)] {
        f = f
            .set(
                &format!("{SLIDE}/picture[{pic}]"),
                props::wire_entries(vec![format!("zorder={order}")]),
            )
            .unwrap();
    }
    let f = f.add("/", NewNode::copy_from(SLIDE)).unwrap().file;
    let dump = f.dump().unwrap().into_items();
    let sources: Vec<_> = dump
        .iter()
        .filter_map(|i| i.props.as_ref()?.get(Key::wire("src"))?.as_text())
        .collect();
    assert_eq!(
        sources,
        [
            IMAGE,
            "cid:/slide[1]/picture[1]",
            "cid:/slide[1]/picture[1]",
            "cid:/slide[1]/picture[1]"
        ]
    );
    check_replay(&f, |copy| {
        for n in 1..=2 {
            let slide = format!("/slide[{n}]");
            for (i, (kind, name)) in [
                ("picture[1]", "Back"),
                ("picture[2]", "Left"),
                ("group[1]", "Pair"),
                ("picture[3]", "Right"),
                ("picture[4]", "Front"),
            ]
            .into_iter()
            .enumerate()
            {
                let path = format!("{slide}/{kind}");
                assert_eq!(prop(copy, &path, "name").as_deref(), Some(name));
                assert_eq!(prop(copy, &path, "zorder"), Some((i + 1).to_string()));
            }
            for k in [1, 2] {
                assert_eq!(
                    prop(copy, &format!("{slide}/zoom[{k}]"), "target"),
                    Some(n.to_string())
                );
            }
        }
    });
}

#[test]
fn a_zoom_inside_a_group_names_the_loss_and_keeps_its_siblings() {
    let f = add(group(pair()), "zoom", &[("target", "1")]);
    let f = edit_xml(&f, |xml| {
        let first = xml.find("<mc:AlternateContent").unwrap();
        let last = xml.find("</mc:AlternateContent>").unwrap() + "</mc:AlternateContent>".len();
        let zoom = &xml[first..last];
        xml.replace(zoom, "")
            .replacen("</p:sp>", &format!("</p:sp>{zoom}"), 1)
    });
    assert!(
        f.dump()
            .unwrap()
            .warnings()
            .iter()
            .any(|w| w.message().contains("zoom") && w.message().contains(SLIDE))
    );
    check_replay(&f, |copy| {
        assert_eq!(prop(copy, GROUP, "zorder").as_deref(), Some("1"));
        for (n, name) in [(1, "First"), (2, "Second")] {
            let path = format!("{GROUP}/shape[{n}]");
            assert_eq!(prop(copy, &path, "name").as_deref(), Some(name));
        }
        assert_eq!(copy.query("zoom").unwrap().count(), 0);
    });
}

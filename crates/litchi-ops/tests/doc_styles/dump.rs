//! What a dump of DOC styles leaves out, and ids that depend on aliases.
use super::{BatchMode, File, FileFormat, Props, add, check, create, open_bytes, read, set};

fn blank() -> File {
    create(FileFormat::Doc).unwrap()
}

/// Replace the only place that holds `from`.
fn patch(file: &File, from: &[u8], to: &[u8]) -> File {
    let mut bytes = file.to_bytes().unwrap();
    let mut found = (0..bytes.len() - from.len()).filter(|&i| bytes[i..].starts_with(from));
    let at = found.next().unwrap();
    assert!(found.next().is_none());
    bytes[at..at + to.len()].copy_from_slice(to);
    open_bytes(bytes).unwrap()
}

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    let back = blank()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap()
        .into_file();
    assert_eq!(back.dump().unwrap().items(), dump.items());
    back
}

fn warnings(file: &File) -> Vec<(String, String)> {
    (file.dump().unwrap().warnings().iter())
        .map(|w| {
            (
                w.property_wire().unwrap_or_default().to_owned(),
                w.message().to_owned(),
            )
        })
        .collect()
}

#[test]
fn a_dump_keeps_the_exclusive_effect_stored_last() {
    let file = blank()
        .batch(
            &[add(&[("name", "Kk"), ("bold", "true"), ("italic", "true")])],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let bold_italic = [0x35, 8, 1, 0x36, 8, 1];
    let (strike, double) = ([0x37, 8, 1], [0x53, 0x2a, 1]);
    let (small, caps) = ([0x3a, 8, 1], [0x3b, 8, 1]);
    for (first, second, lost, kept) in [
        (strike, double, "strike", "dstrike"),
        (double, strike, "dstrike", "strike"),
        (small, caps, "smallCaps", "caps"),
        (caps, small, "caps", "smallCaps"),
    ] {
        let unused = patch(&file, &bold_italic, &[first, second].concat());
        let used = unused
            .set(
                "/body/p[1]",
                Props::from_wire([("style", "Kk"), ("text", "Label")]),
            )
            .unwrap();
        for source in [unused, used] {
            check(&source, "/styles/Kk", lost, "true");
            check(&source, "/styles/Kk", kept, "true");
            let warned = warnings(&source);
            assert!(
                warned
                    .iter()
                    .any(|(key, text)| key == lost && text.contains("/styles/Kk")),
                "{warned:?}"
            );
            let back = replay(&source);
            check(&back, "/styles/Kk", kept, "true");
            assert_eq!(read(&back, "/styles/Kk", lost), None);
            if source.get("/body/p[1]/r[1]").is_ok() {
                let run = "/body/p[1]/r[1]";
                check(&back, run, &kept.replace("lC", "lc"), "true");
                assert_eq!(read(&back, run, &lost.replace("lC", "lc")), None);
            }
        }
    }
}

#[test]
fn a_run_overrides_the_exclusive_effect_of_its_style() {
    let file = blank()
        .batch(
            &[
                add(&[("name", "Kk"), ("caps", "true")]),
                set("/body/p[1]", &[("style", "Kk"), ("text", "Label")]),
                set("/body/p[1]/r[1]", &[("italic", "true")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    let file = patch(&file, &[0x36, 8, 1], &[0x3a, 8, 1]);
    let back = replay(&file);
    check(&back, "/styles/Kk", "caps", "true");
    check(&back, "/body/p[1]/r[1]", "smallcaps", "true");
    check(&back, "/body/p[1]/r[1]", "caps", "false");
}

#[test]
fn a_run_whose_styles_supply_both_exclusive_effects_replays() {
    let file = blank()
        .batch(
            &[
                add(&[("name", "Base"), ("strike", "true")]),
                add(&[("name", "Kid"), ("dstrike", "true")]),
                set("/styles/Kid", &[("basedOn", "Base")]),
                set("/body/p[1]", &[("style", "Kid"), ("text", "Label")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    assert_eq!(warnings(&file), []);
    let back = replay(&file);
    for key in ["strike", "dstrike"] {
        check(&back, "/body/p[1]/r[1]", key, "true");
    }
}

#[test]
fn stored_style_flags_replay_and_unwritable_flags_are_named() {
    let file = blank()
        .batch(
            &[
                add(&[("name", "First")]),
                add(&[("name", "Kk"), ("bold", "true")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    assert_eq!(warnings(&file), []);
    // The flags precede the counted name.
    for (flags, key) in [
        (0x1000_u16, "qFormat"),
        (0x100, "semiHidden"),
        (0x200, "locked"),
        (0x800, "unhideWhenUsed"),
        (2, "hidden"),
        (1, "autoRedefine"),
    ] {
        let from = [0, 0, 2, 0, b'K', 0, b'k', 0];
        let mut to = from;
        to[..2].copy_from_slice(&flags.to_le_bytes());
        let changed = patch(&file, &from, &to);
        check(&changed, "/styles/Kk", key, "true");
        if flags > 2 {
            assert_eq!(warnings(&changed), []);
            check(&replay(&changed), "/styles/Kk", key, "true");
            continue;
        }
        assert_eq!(
            warnings(&changed),
            [(
                key.to_owned(),
                format!("dump skipped parts of DOC styles, the first `{key}` of `Kk`")
            )]
        );
    }
}

#[test]
fn an_alias_of_a_foreign_user_style_is_not_its_id() {
    let file = blank()
        .batch(
            &[add(&[("name", "heading 1"), ("id", "Heading1")])],
            BatchMode::Atomic,
        )
        .unwrap()
        .into_file();
    check(&file, "/styles/Heading1", "id", "Heading1");
    // Word gives each session that changes a style another number.
    let foreign = patch(&file, b"CTIL", &[0x4f, 0x12, 0x9a, 0]);
    check(&foreign, "/styles/heading1", "id", "heading1");
    check(&foreign, "/styles/Heading1", "id", "heading1");
    assert_eq!(
        read(&foreign, "/styles/Heading1", "name").as_deref(),
        Some("heading 1")
    );
}

#[test]
fn many_styles_with_a_new_font_each_share_one_publication() {
    let names = (0..1000).map(|i| format!("Face {i}")).collect::<Vec<_>>();
    let items = (names.iter())
        .map(|name| add(&[("name", name), ("font", name)]))
        .collect::<Vec<_>>();
    let file = blank()
        .batch(&items, BatchMode::Atomic)
        .unwrap()
        .into_file();
    check(&file, "/styles/Face999", "font", "Face 999");
    assert!(file.to_bytes().unwrap().len() < 1 << 20);
}

#[test]
fn a_dump_over_the_item_limit_leaves_out_all_styles() {
    let limit = litchi_ops::transaction::SemanticLimits::default().max_operations();
    // A style with a parent takes two items.
    let styles = 4000;
    let mut items = Vec::new();
    for n in 0..styles {
        let mut item = add(&[]);
        let parent = if n == 0 { "Normal" } else { "Custom0" };
        item.props = Some(Props::from_wire([
            ("name", format!("Custom{n}")),
            ("basedOn", parent.to_owned()),
        ]));
        items.push(item);
    }
    let file = blank().batch(&items, BatchMode::Atomic).unwrap();
    let mut items = Vec::new();
    for _ in 0..=limit - 2 * styles {
        let mut item = add(&[("text", "a")]);
        item.parent = Some("/body".into());
        item.kind = Some("paragraph".into());
        items.push(item);
    }
    let mut file = file.into_file();
    items.push(set("/body/p[2]", &[("style", "Custom7")]));
    for group in items.chunks(2000) {
        file = file.batch(group, BatchMode::Atomic).unwrap().into_file();
    }
    let dump = file.dump().unwrap();
    assert!(dump.items().len() <= limit);
    let mut text = 0;
    for item in dump.items() {
        assert_ne!(item.parent.as_deref(), Some("/styles"));
        assert!(!item.path.as_deref().unwrap_or("").starts_with("/styles"));
        let Some(props) = &item.props else { continue };
        assert!(props.get(litchi_ops::Key::wire("style")).is_none());
        assert!(props.get(litchi_ops::Key::wire("styleId")).is_none());
        text += usize::from(props.get(litchi_ops::Key::wire("text")).is_some());
    }
    assert!(text > limit - 2 * styles);
    let limited = "dump skipped DOC styles at the batch item limit";
    let messages = dump.warnings().iter().filter(|w| w.message() == limited);
    assert_eq!(messages.count(), 1);
    blank().batch(dump.items(), BatchMode::Atomic).unwrap();
}

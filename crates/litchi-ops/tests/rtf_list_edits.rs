//! Automatic numbering and scoped list changes.
#![cfg(feature = "rtf")]
#![allow(clippy::unwrap_used, reason = "fixed fixtures")]
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, batch, create, open_bytes};

fn edit(file: &File, commands: &str) -> File {
    let items = batch::from_bytes(commands.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file
        .batch(&items, BatchMode::Atomic)
        .unwrap_or_else(|e| panic!("{commands}: {e}"));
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
    open_bytes(result.file().to_bytes().unwrap()).unwrap()
}

fn prop(file: &File, n: usize, key: &str) -> Option<String> {
    let path = format!("/body/p[{n}]");
    let node = file.get(&path).unwrap();
    node.view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

#[test]
fn ordered_bullet_existing_and_restart() {
    let file = create(FileFormat::Rtf).unwrap();
    let file = edit(
        &file,
        r#"[{"command":"add","parent":"/body","type":"p","props":{"text":"One {x} \\ 😀 שלום","listStyle":"ordered","start":7}},{"command":"add","parent":"/body","type":"p","props":{"text":"Two","listStyle":"ordered","numLevel":1}},{"command":"add","parent":"/body","type":"p","props":{"text":"Three","listStyle":"bullet"}},{"command":"add","parent":"/body","type":"p","props":{"text":"Four","numId":1,"numLevel":0}}]"#,
    );
    for (n, key, value) in [
        (1, "start", "7"),
        (1, "numFmt", "decimal"),
        (3, "numFmt", "bullet"),
        (1, "listStyle", "ordered"),
        (2, "numId", "1"),
        (2, "numLevel", "1"),
        (3, "listStyle", "bullet"),
        (4, "start", "7"),
    ] {
        assert_eq!(prop(&file, n, key).as_deref(), Some(value), "{n} {key}");
    }
    let held = file.to_bytes().unwrap();
    assert!(String::from_utf8_lossy(&held).contains(r"\leveltext\'01\u8226 ?;"));
    for fields in [
        r#""start":7,"numId":1,"numLevel":0,"listStyle":"ordered""#,
        r#""listStyle":"ordered","numLevel":0,"numId":1,"start":7"#,
    ] {
        let json = format!(r#"[{{"command":"set","path":"/body/p[1]","props":{{{fields}}}}}]"#);
        assert_eq!(edit(&file, &json).to_bytes().unwrap(), held);
    }
    let file = edit(
        &file,
        r#"[{"command":"set","path":"/body/p[2]","props":{"start":4}},{"command":"set","path":"/body/p[1]","props":{"listStyle":"none"}}]"#,
    );
    assert_eq!(prop(&file, 1, "numId"), None);
    assert_eq!(prop(&file, 2, "start").as_deref(), Some("4"));
    assert_eq!(prop(&file, 4, "start").as_deref(), Some("7"));
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for n in 1..=4 {
        for key in ["listStyle", "start", "numId", "numLevel", "numFmt"] {
            assert_eq!(
                prop(replay.file(), n, key),
                prop(&file, n, key),
                "{n} {key}"
            );
        }
    }
}

#[test]
fn setting_a_list_does_not_affect_a_neighbor() {
    let file = open_bytes(br"{\rtf1\ansi\pard One\par Two\par Three\par}".to_vec()).unwrap();
    let file = edit(
        &file,
        r#"[{"command":"set","path":"/body/p[2]","props":{"numLevel":2,"listStyle":"ordered","start":3}}]"#,
    );
    assert_eq!(prop(&file, 2, "start").as_deref(), Some("3"));
    assert_eq!(prop(&file, 3, "numId"), None);
    let file = edit(
        &file,
        r#"[{"command":"set","path":"/body/p[2]","props":{"listStyle":"bullet"}},{"command":"set","path":"/body/p[2]","props":{"numId":1,"numLevel":2}}]"#,
    );
    assert_eq!(prop(&file, 2, "start").as_deref(), Some("3"));
    assert_eq!(prop(&file, 3, "numId"), None);
}

#[test]
fn nested_bullets_do_not_restart_the_outer_counter() {
    let file = edit(
        &create(FileFormat::Rtf).unwrap(),
        r#"[
        {"command":"add","parent":"/body","type":"p","props":{"text":"First","listStyle":"ordered"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Detail","listStyle":"bullet","numLevel":1}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Next","listStyle":"ordered"}}
    ]"#,
    );
    assert_eq!(prop(&file, 1, "numId"), prop(&file, 3, "numId"));
    assert_ne!(prop(&file, 1, "numId"), prop(&file, 2, "numId"));
}

#[test]
fn original_level_is_retained_when_the_style_changes_in_either_order() {
    let original = edit(
        &create(FileFormat::Rtf).unwrap(),
        r#"[{"command":"add","parent":"/body","type":"p","props":{"text":"Level","listStyle":"bullet","numLevel":2}}]"#,
    );
    for props in [
        r#""listStyle":"ordered","numLevel":2"#,
        r#""numLevel":2,"listStyle":"ordered""#,
    ] {
        let json = format!(r#"[{{"command":"set","path":"/body/p[1]","props":{{{props}}}}}]"#);
        let changed = edit(&original, &json);
        assert_eq!(prop(&changed, 1, "numLevel").as_deref(), Some("2"));
        assert_eq!(prop(&changed, 1, "listStyle").as_deref(), Some("ordered"));
        assert_eq!(
            changed.to_bytes().unwrap(),
            edit(&changed, &json).to_bytes().unwrap()
        );
    }
}

#[test]
fn story_numbering_is_published_before_the_next_list() {
    let file = open_bytes(br"{\rtf1\ansi\sectd{\header\pard Header\par}{\footer\pard Footer\par}\pard Body{\super\chftn{\footnote\pard Note}}\par}".to_vec()).unwrap();
    let file = edit(
        &file,
        r#"[
      {"command":"set","path":"/header[1]/p[1]","props":{"listStyle":"ordered","start":6}},
      {"command":"set","path":"/footer[1]/p[1]","props":{"listStyle":"ordered","start":8}},
      {"command":"set","path":"/footnote[1]/p[1]","props":{"listStyle":"ordered","start":3}},
      {"command":"set","path":"/body/p[1]","props":{"listStyle":"bullet"}}
    ]"#,
    );
    let read = |f: &File, name: &str| {
        f.get(&format!("/{name}[1]/p[1]"))
            .unwrap()
            .view()
            .format()
            .unwrap()
            .find(|p| p.key() == "start")
            .map(|p| p.to_string())
    };
    assert_eq!(read(&file, "header").as_deref(), Some("6"));
    assert_eq!(read(&file, "footer").as_deref(), Some("8"));
    let doc = litchi_rtf::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let note = litchi_rtf::edit::StoryPlaces::new(&doc)
        .unwrap()
        .document(litchi_rtf::edit::StoryId::Note(0), None)
        .unwrap();
    let id = note
        .body()
        .paragraphs()
        .next()
        .unwrap()
        .format()
        .list_override()
        .unwrap();
    let (_, list) = doc
        .raw()
        .list_override_table()
        .resolve(id, doc.raw().list_table())
        .unwrap();
    assert_eq!(list.levels[0].start_at, 3);
    assert_eq!(prop(&file, 1, "listStyle").as_deref(), Some("bullet"));
    let dump = file.dump().unwrap();
    let replay = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(read(replay.file(), "header").as_deref(), Some("6"));
    assert_eq!(read(replay.file(), "footer").as_deref(), Some("8"));
}

#[test]
fn new_story_lists_do_not_resolve_other_dangling_references() {
    let file = open_bytes(
        br"{\rtf1\ansi\sectd{\header\pard Header\par}\pard\ls1\ilvl0 Body\par}".to_vec(),
    )
    .unwrap();
    let file = edit(
        &file,
        r#"[{"command":"set","path":"/header[1]/p[1]","props":{"listStyle":"ordered"}}]"#,
    );
    assert_eq!(prop(&file, 1, "listStyle"), None);
    let bytes = file.to_bytes().unwrap();
    assert!(String::from_utf8_lossy(&bytes).contains(r"\ls2"));
}

#[test]
fn ordinary_numbered_text_appends_share_a_publication() {
    let file = create(FileFormat::Rtf).unwrap();
    let item = r#"{"command":"add","parent":"/body","type":"paragraph","props":{"text":"Item {😀} שלום","listStyle":"ordered"}}"#;
    let json = format!("[{}]", [item; 64].join(","));
    let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
    let result = file.batch(&items, BatchMode::Atomic).unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    assert_eq!(
        prop(result.file(), 64, "numId"),
        prop(result.file(), 1, "numId")
    );
    assert_eq!(
        result
            .file()
            .get("/body/p[64]")
            .unwrap()
            .view()
            .text()
            .unwrap()
            .unwrap(),
        "Item {😀} שלום"
    );
}

fn three_items() -> String {
    let file = create(FileFormat::Rtf).unwrap();
    let mut source = file;
    for name in ["A", "B", "C"] {
        source = edit(
            &source,
            &format!(
                r#"[{{"command":"add","parent":"/body","type":"p","props":{{"text":"{name}","listStyle":"ordered"}}}}]"#
            ),
        );
    }
    String::from_utf8(source.to_bytes().unwrap()).unwrap()
}

#[test]
fn obsolete_markers_do_not_survive_renumbering() {
    for marker in ["pntext", "listtext"] {
        let mut source = three_items();
        for (i, text) in ["A", "B", "C"].iter().enumerate() {
            source = source.replace(
                &format!("{{{text}}}"),
                &format!(r"{{\{marker} {}.\tab}}{{{text}}}", i + 1),
            );
        }
        assert_eq!(source.matches(marker).count(), 3);
        let original = open_bytes(source.into_bytes()).unwrap();
        let edited = edit(
            &original,
            r#"[{"command":"set","path":"/body/p[1]","props":{"listStyle":"none"}}]"#,
        );
        let bytes = edited.to_bytes().unwrap();
        let text = String::from_utf8_lossy(&bytes);
        assert!(!text.contains(marker), "{text}");
        assert_eq!(prop(&edited, 3, "numId").as_deref(), Some("1"));
    }
}

#[test]
fn replay_warns_when_it_normalizes_list_formats() {
    let input = three_items();
    for changed in [
        input.replace(r"\levelnfc0", r"\levelnfc1"),
        input.replace(r"\'00.;", r"\'00);"),
    ] {
        let dump = open_bytes(changed.into_bytes()).unwrap().dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("list definitions"))
                .count(),
            1
        );
        create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
    }
}

#[test]
fn numbered_aliases_and_existing_documents_use_one_operation_per_paragraph() {
    for (kind, preexisting, n) in [
        ("p", false, 8),
        ("paragraph", true, 8),
        ("paragraph", false, 5001),
    ] {
        let mut file = create(FileFormat::Rtf).unwrap();
        if preexisting {
            file = edit(
                &file,
                r#"[{"command":"add","parent":"/body","type":"p","props":{"text":"Start","listStyle":"ordered","start":8}}]"#,
            );
        }
        let command = format!(
            r#"{{"command":"add","parent":"/body","type":"{kind}","props":{{"text":"Item","listStyle":"ordered"}}}}"#
        );
        let json = format!("[{}]", vec![command; n].join(","));
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        let result = file.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(result.diagnostics().commits(), 1);
        assert_eq!(
            prop(result.file(), n + usize::from(preexisting), "start"),
            prop(result.file(), 1, "start")
        );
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
    }
}

#[test]
fn unresolved_list_keeps_the_only_label_on_the_next_paragraph() {
    let file = open_bytes(
        br"{\rtf1{\pntext 3.\tab}\pard\ls1 A\par{\pntext 4.\tab}\pard\ls1 B\par}".to_vec(),
    )
    .unwrap();
    let next = edit(
        &file,
        r#"[{"command":"set","path":"/body/p[1]","props":{"listStyle":"none"}}]"#,
    );
    let bytes = next.to_bytes().unwrap();
    let raw = String::from_utf8_lossy(&bytes);
    assert!(!raw.contains("3."));
    assert!(raw.contains(r"{\pntext 4.\tab}"));
}

#[test]
fn initial_run_direction_is_independent_of_paragraph_direction() {
    let blank = create(FileFormat::Rtf).unwrap();
    let file = edit(
        &blank,
        r#"[{"command":"add","parent":"/body","type":"p","props":{"rtl":true,"text":"שלום","direction":"ltr"}}]"#,
    );
    let replay = blank
        .batch(file.dump().unwrap().into_items(), BatchMode::Atomic)
        .unwrap();
    for doc in [&file, replay.file()] {
        assert_eq!(prop(doc, 1, "direction").as_deref(), Some("ltr"));
        let node = doc.get("/body/p[1]/r[1]").unwrap();
        assert!(
            node.view()
                .format()
                .unwrap()
                .any(|p| p.key() == "rtl" && p.to_string() == "true")
        );
    }
}

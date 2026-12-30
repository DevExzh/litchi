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
    assert!(String::from_utf8_lossy(&held).contains(r"\leveltext\'01\uc0\u8226 ;"));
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
fn replay_preserves_custom_list_formats() {
    let input = three_items();
    for changed in [
        input.replace(r"\levelnfc0", r"\levelnfc1"),
        input.replace(r"\'00.;", r"\'00);"),
    ] {
        let file = open_bytes(changed.into_bytes()).unwrap();
        let dump = file.dump().unwrap();
        assert!(
            !dump
                .warnings()
                .iter()
                .any(|w| w.message().contains("list definitions"))
        );
        let replay = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), BatchMode::Atomic)
            .unwrap();
        let original = litchi_rtf::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let copied = litchi_rtf::Package::from_bytes(&replay.file().to_bytes().unwrap()).unwrap();
        assert_eq!(original.lists(), copied.lists());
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

#[test]
fn explicit_then_automatic_ids_match_separate_commands() {
    for (id, definition) in [(2, 1), (7, 1), (7, 9)] {
        let file = edit(
            &create(FileFormat::Rtf).unwrap(),
            &format!(
                r#"[{{"command":"add","parent":"/body","type":"p","props":{{"text":"First","listStyle":"ordered","numId":{id}}}}}]"#
            ),
        );
        let raw = String::from_utf8(file.to_bytes().unwrap())
            .unwrap()
            .replace(r"\listid1", &format!(r"\listid{definition}"));
        let file = open_bytes(raw.into_bytes()).unwrap();
        let first = r#"{"command":"add","parent":"/body","type":"p","props":{"text":"Explicit","listStyle":"ordered","numId":1}}"#;
        let second = r#"{"command":"add","parent":"/body","type":"p","props":{"text":"Auto","listStyle":"bullet"}}"#;
        let together = edit(&file, &format!("[{first},{second}]"));
        let separate = edit(&edit(&file, &format!("[{first}]")), &format!("[{second}]"));
        assert_eq!(prop(&together, 3, "numId"), prop(&separate, 3, "numId"));
        assert_eq!(
            prop(&together, 3, "numId"),
            Some(if id == 2 { "3" } else { "2" }.to_owned())
        );
    }
}

#[test]
fn an_explicit_id_never_resolves_someone_elses_reference() {
    for extra in [
        r"{\header\pard\ls2 H\par}",
        r"\pard\ls2 X\par",
        r"{\super\chftn{\footnote\pard\ls2 N}}",
        r"\trowd\cellx1440\pard\intbl\ls2 X\cell\row",
    ] {
        let source =
            format!(r"{{\rtf1\ansi\sectd{{\footer\pard Footer\par}}{extra}\pard Body\par}}");
        let file = open_bytes(source.into_bytes()).unwrap();
        for path in ["/footer[1]/p[1]", "/body/p[1]"] {
            let json = format!(
                r#"[{{"command":"set","path":"{path}","props":{{"listStyle":"ordered","NuMiD":2}}}}]"#
            );
            let items =
                batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
            let error = file.batch(&items, BatchMode::Atomic).unwrap_err();
            assert_eq!(
                error.code(),
                litchi_ops::Code::UnsupportedProperty,
                "{path} {extra}"
            );
            assert_eq!(error.property_wire(), Some("NuMiD"));
        }
    }
}

#[test]
fn structural_edits_invalidate_only_affected_list_counters() {
    for marker in ["listtext", "pntext"] {
        let mut source = three_items();
        for (i, text) in ["A", "B", "C"].iter().enumerate() {
            source = source.replace(
                &format!("{{{text}}}"),
                &format!(r"{{\{marker} {}.\tab}}{{{text}}}", i + 1),
            );
        }
        let source = open_bytes(source.into_bytes()).unwrap();
        for command in [
            r#"{"command":"move","path":"/body/p[1]","index":2}"#,
            r#"{"command":"remove","path":"/body/p[1]"}"#,
            r#"{"command":"add","parent":"/body","type":"p","index":1,"props":{"text":"Inserted","numId":1}}"#,
            r#"{"command":"swap","path":"/body/p[1]","path2":"/body/p[3]"}"#,
        ] {
            let result = edit(&source, &format!("[{command}]"));
            let output = String::from_utf8(result.to_bytes().unwrap()).unwrap();
            assert_eq!(
                output.matches(marker).count(),
                usize::from(command.contains("Inserted")),
                "{output}"
            );
        }
        let original = edit(
            &source,
            r#"[{"command":"set","path":"/body/p[1]","props":{"text":"Edited"}}]"#,
        );
        assert_eq!(
            String::from_utf8(original.to_bytes().unwrap())
                .unwrap()
                .matches(marker)
                .count(),
            3
        );
    }
}

#[test]
fn dangling_story_reference_is_not_used_as_a_new_definition_id() {
    let base =
        open_bytes(br"{\rtf1\ansi\sectd{\header\pard\ls2\ilvl0 H\par}\pard Body\par}".as_slice())
            .unwrap();
    let after = edit(
        &base,
        r#"[
      {"command":"add","parent":"/body","type":"p","props":{"text":"Explicit","listStyle":"ordered","numId":1}},
      {"command":"add","parent":"/body","type":"p","props":{"text":"Auto","listStyle":"bullet"}}
    ]"#,
    );
    let doc = litchi_rtf::Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
    assert!(doc.lists().iter().all(|l| l.id != 2));
    assert!(doc.list_overrides().iter().all(|l| l.index != 2));
    assert_eq!(prop(&after, 3, "numId").as_deref(), Some("3"));
}

#[test]
fn missing_override_ordinals_cannot_show_a_different_lists_marker_in_word() {
    let base=open_bytes(br"{\rtf1\ansi\sectd{\header\pard\ls2\ilvl0 H\par}{\footer\pard\ls3\ilvl0 F\par}\pard Body\par}".as_slice()).unwrap();
    let first = r#"{"command":"add","parent":"/body","type":"p","props":{"text":"Explicit","listStyle":"ordered","numId":1}}"#;
    let next = r#"{"command":"add","parent":"/body","type":"p","props":{"text":"Auto","listStyle":"bullet"}}"#;
    let combined = edit(&base, &format!("[{first},{next}]"));
    let separate = edit(&edit(&base, &format!("[{first}]")), &format!("[{next}]"));
    for result in [combined, separate] {
        let doc = litchi_rtf::Package::from_bytes(&result.to_bytes().unwrap()).unwrap();
        let overrides = doc.list_overrides();
        assert_eq!(overrides.len(), 4);
        for entry in &overrides[1..3] {
            assert!(
                entry.list_id < -1,
                "Word rejects -1 as a list definition ID"
            );
            let level = &doc.raw().list_table().get(entry.list_id).unwrap().levels[0];
            assert_eq!(level.level_type, litchi_rtf::ListLevelType::None);
            assert!(level.number_text.is_empty());
        }
        assert_eq!(prop(&result, 3, "numId").as_deref(), Some("4"));
        assert!(
            doc.list_overrides()
                .iter()
                .all(|x| !matches!(x.index, 2 | 3))
        );
    }
}

#[test]
fn a_dump_with_more_runs_than_commands_still_replays() {
    let mut src = three_items();
    let at = src.find(r"{\pard").unwrap();
    src.truncate(at);
    src.push_str(&r"{\pard\plain\ls1\ilvl0 Item\par}".repeat(5_001));
    src.push('}');
    let file = open_bytes(src.into_bytes()).unwrap();
    let dump = file.dump().unwrap();
    assert!(dump.items().len() <= 10_000);
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.message().contains("limit"))
    );
    let replay = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let bytes = replay.file().to_bytes().unwrap();
    let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    assert_eq!(doc.paragraph_count(), 5001);
    assert!(
        doc.body()
            .paragraphs()
            .all(|p| p.to_text() == "Item" && p.format().list_override() == Some(1))
    );
}

#[test]
fn large_run_keeps_its_text_and_font_at_the_event_limit() {
    let text = "a".repeat(litchi_rtf::SourceLimits::DEFAULT_MAX_EVENTS);
    let input = format!(r"{{\rtf1{{\fonttbl{{\f0 Arial;}}}}\pard\f0 {text}\par}}");
    let file = open_bytes(input.into_bytes()).unwrap();
    let dump = file.dump().unwrap();
    let restored = create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    let bytes = restored.file().to_bytes().unwrap();
    let doc = litchi_rtf::Package::from_bytes(&bytes).unwrap();
    assert!(doc.text().trim_end() == text);
    assert!(String::from_utf8_lossy(&bytes).contains("Arial"));
}

#[test]
fn compact_overrides_ignore_large_definition_numbers() {
    for n in [1699926391, i32::MAX] {
        let raw = three_items().replace(r"\listid1", &format!(r"\listid{n}"));
        let file = edit(
            &open_bytes(raw.into_bytes()).unwrap(),
            r#"[
          {"command":"add","parent":"/body","type":"p","props":{"text":"Bullet","listStyle":"bullet"}},
          {"command":"add","parent":"/body","type":"p","props":{"text":"Restart","listStyle":"ordered","start":3}}
        ]"#,
        );
        assert_eq!(prop(&file, 4, "numId").as_deref(), Some("2"));
        assert_eq!(prop(&file, 5, "numId").as_deref(), Some("3"));
        assert_eq!(prop(&file, 5, "start").as_deref(), Some("3"));
    }
}

#[test]
fn replayed_runs_use_their_own_list_paragraph_and_break_boundaries() {
    let list = three_items().replace("{B}", r"{B}{\b bold}");
    for raw in [
        list.as_str(),
        r"{\rtf1\ansi\pard A\line B\line C\par D\line\line E\par}",
    ] {
        let file = open_bytes(raw.as_bytes()).unwrap();
        let dump = file.dump().unwrap();
        for mode in [BatchMode::BestEffort, BatchMode::Atomic] {
            let result = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert!(
                result
                    .value()
                    .iter()
                    .all(|v| !matches!(v, litchi_ops::ItemResult::Failed(_))),
                "{:?}",
                result.value()
            );
            let text = |f: &File| {
                litchi_rtf::Package::from_bytes(&f.to_bytes().unwrap())
                    .unwrap()
                    .text()
                    .to_owned()
            };
            assert_eq!(text(result.file()), text(&file));
        }
    }
}

#[test]
fn all_fallback_groups_are_invalidated_together() {
    let mut raw = three_items();
    for name in ["A", "B", "C"] {
        raw = raw.replace(
            &format!("{{{name}}}"),
            &format!(r"{{\listtext 1.\tab}}{{\pntext 1.\tab}}{{{name}}}"),
        );
    }
    let file = open_bytes(raw.into_bytes()).unwrap();
    for cmd in [
        r#"[{"command":"move","path":"/body/p[1]","index":2}]"#,
        r#"[{"command":"remove","path":"/body/p[1]"}]"#,
        r#"[{"command":"set","path":"/body/p[1]","props":{"listStyle":"none"}}]"#,
    ] {
        let raw = String::from_utf8(edit(&file, cmd).to_bytes().unwrap()).unwrap();
        assert!(!raw.contains(r"\listtext") && !raw.contains(r"\pntext"));
    }
}

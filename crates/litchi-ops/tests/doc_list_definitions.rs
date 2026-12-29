//! List definitions, their levels and instances in binary Word documents.
#![cfg(feature = "doc")]
use litchi_core::FileFormat;
use litchi_doc::Package;
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, Props,
    batch::{Options, Unsupported},
    create, open_bytes,
};

const LIST: &str = "/numbering/abstractNum[1]";

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).unwrap();
    let value = node.view().format().unwrap().find(|p| p.key() == key);
    value.map(|p| p.to_string())
}

fn labels(file: &File) -> Vec<String> {
    let native = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let elements = native.document().elements_with_list_labels().unwrap();
    (elements.into_iter())
        .map(|e| {
            e.label
                .map(|s| s.unwrap().text().to_owned())
                .unwrap_or_default()
        })
        .collect()
}

fn blank() -> File {
    create(FileFormat::Doc).unwrap()
}

fn add(file: &File, parent: &str, kind: &'static str, props: &[(&'static str, &str)]) -> File {
    let mut node = NewNode::wire(kind);
    for (key, value) in props {
        node = node.prop(Key::wire(*key), *value);
    }
    let file = file.add(parent, node).unwrap();
    open_bytes(file.to_bytes().unwrap()).unwrap()
}

fn replayed(file: &File) -> File {
    let dump = file.dump().unwrap();
    let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    let again = replay.file().dump().unwrap();
    assert_eq!(again.items(), dump.items());
    replay.file().clone()
}

fn items(json: &'static str) -> Vec<BatchItem<'static>> {
    serde_json::from_str(json).unwrap()
}

#[test]
fn definitions_take_the_keys_of_a_template_and_of_each_level() {
    let file = add(
        &blank(),
        "/numbering",
        "abstractNum",
        &[
            ("type", "multilevel"),
            ("name", "Outline"),
            ("format", "upperRoman"),
            ("start", "3"),
            ("level1.format", "upperLetter"),
            ("level1.text", "%1.%2)"),
            ("level1.indent", "1000"),
            ("level1.hanging", "500"),
            ("level1.justification", "right"),
            ("level1.suff", "space"),
            ("level1.font", "Arial"),
            ("level1.size", "14pt"),
            ("level1.color", "FF0000"),
            ("level1.bold", "true"),
            ("level1.italic", "false"),
            ("level2.format", "bullet"),
        ],
    );
    for (path, key, value) in [
        ("", "type", "multilevel"),
        ("", "name", "Outline"),
        ("/level[1]", "format", "upperRoman"),
        ("/level[1]", "start", "3"),
        ("/level[1]", "indent", "720"),
        ("/level[2]", "lvlText", "%1.%2)"),
        ("/level[2]", "format", "upperLetter"),
        ("/level[2]", "indent", "1000"),
        ("/level[2]", "hanging", "500"),
        ("/level[2]", "justification", "right"),
        ("/level[2]", "suff", "space"),
        ("/level[2]", "font", "Arial"),
        ("/level[2]", "size", "14pt"),
        ("/level[2]", "color", "#FF0000"),
        ("/level[2]", "bold", "true"),
        ("/level[2]", "italic", "false"),
        ("/level[3]", "lvlText", "▪"),
        ("/level[9]", "format", "upperRoman"),
    ] {
        let path = format!("{LIST}{path}");
        assert_eq!(
            prop(&file, &path, key).as_deref(),
            Some(value),
            "{path} {key}"
        );
        {
            let same = file.set(&*path, Props::from_wire([(key, value)])).unwrap();
            assert!(
                same.to_bytes().unwrap() == file.to_bytes().unwrap(),
                "{path} {key}"
            );
        }
    }
    let used = add(&file, "/numbering", "num", &[("abstractNumId", "0")]);
    assert_eq!(
        prop(&used, "/numbering/num[1]", "startOverride.0").as_deref(),
        Some("3")
    );
    let used = used
        .set(
            "/body/p[1]",
            Props::from_wire([("numId", "1"), ("text", "A")]),
        )
        .unwrap();
    let used = add(
        &used,
        "/body",
        "paragraph",
        &[("text", "B"), ("numId", "1"), ("numLevel", "1")],
    );
    assert_eq!(labels(&used), ["III.", "III.A)"]);
    assert_eq!(labels(&replayed(&used)), labels(&used));
}

#[test]
fn levels_change_in_place_and_undo_exactly() {
    let file = add(
        &blank(),
        "/numbering",
        "num",
        &[("format", "decimal"), ("start", "4")],
    );
    let file = file
        .set(
            "/body/p[1]",
            Props::from_wire([("numId", "1"), ("text", "A")]),
        )
        .unwrap();
    assert_eq!(labels(&file), ["4."]);
    let item = items(
        r#"[{"command":"set","path":"/numbering/abstractNum[1]/level[1]","props":{
            "format":"lowerRoman","lvlText":"<%1>","isLgl":true,"suff":"nothing","justification":"center"}},
           {"command":"set","path":"/numbering/abstractNum[1]/level[3]","props":{"lvlRestart":1}}]"#,
    );
    let changed = file.batch(&item, BatchMode::Atomic).unwrap();
    assert_eq!(labels(changed.file()), ["<iv>"]);
    let level = "/numbering/abstractNum[1]/level[3]";
    assert_eq!(
        prop(changed.file(), level, "lvlRestart").as_deref(),
        Some("1")
    );
    let undone = changed.patch().inverse().apply(changed.file()).unwrap();
    assert!(undone.to_bytes().unwrap() == file.to_bytes().unwrap());
    replayed(changed.file());

    let there_and_back = items(
        r#"[{"command":"set","path":"/numbering/abstractNum[1]/level[1]","props":{"format":"upperRoman"}},
           {"command":"set","path":"/numbering/abstractNum[1]/level[1]","props":{"format":"decimal"}}]"#,
    );
    let same = file.batch(&there_and_back, BatchMode::Atomic).unwrap();
    assert_eq!(labels(same.file()), ["4."]);

    let replaced = add(
        &file,
        LIST,
        "level",
        &[("ilvl", "0"), ("format", "upperLetter")],
    );
    assert_eq!(labels(&replaced), ["A."]);
    assert_eq!(
        prop(&replaced, "/numbering/abstractNum[1]/level[1]", "indent"),
        None
    );
}

#[test]
fn lists_with_one_level_gain_the_others_but_never_lose_them() {
    let file = add(
        &blank(),
        "/numbering",
        "abstractNum",
        &[("type", "singleLevel")],
    );
    assert!(file.get("/numbering/abstractNum[1]/level[2]").is_err());
    replayed(&file);
    let error = file
        .add(LIST, NewNode::wire("level").prop(Key::wire("ilvl"), "1"))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("ilvl"));
    let deep = file
        .set(LIST, Props::from_wire([("type", "multilevel")]))
        .unwrap();
    assert_eq!(
        prop(&deep, "/numbering/abstractNum[1]/level[2]", "format").as_deref(),
        Some("lowerLetter")
    );
    let error = deep
        .set(LIST, Props::from_wire([("type", "singleLevel")]))
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("type"));
}

#[test]
fn refusals_name_the_key_and_keep_the_other_keys_under_warn() {
    let base = add(&blank(), "/numbering", "abstractNum", &[("name", "Taken")]);
    let base = add(&base, "/numbering", "abstractNum", &[("name", "Other")]);
    let level = "/numbering/abstractNum[2]/level[2]";
    let list = "/numbering/abstractNum[2]";
    let warn = Options::new().unsupported(Unsupported::Warn);
    let unsupported = [
        (level, "FORMAT", "bahtText"),
        (level, "Color", "accent1"),
        (level, "lvlText", "%3"),
        (level, "lvlText", "%1%1%1"),
        (level, "lvlRestart", "2"),
        (level, "text", "x"),
        (level, "underline", "single"),
        (list, "name", "Taken"),
        (list, "Type", "singleLevel"),
        (list, "level1.format", "decimal"),
    ];
    for (path, key, value) in unsupported {
        let error = base
            .set(path, Props::from_wire([(key, value)]))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty, "{key} {error}");
        assert_eq!(error.property_wire(), Some(key), "{key}");
        let good = match (path == list, key) {
            (true, "name") => ("type", "multilevel"),
            (true, _) => ("name", "New"),
            _ => ("suff", "space"),
        };
        for pair in [[(key, value), good], [good, (key, value)]] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(pair));
            let single = base.apply_with(&item, &warn).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some(key));
            assert_eq!(prop(single.file(), path, good.0).as_deref(), Some(good.1));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = base.batch_with([&item, &item], &warn.mode(mode)).unwrap();
                for result in batch.value() {
                    let ItemResult::Applied(result) = result else {
                        panic!("{key}")
                    };
                    assert_eq!(result.warnings.len(), 1);
                    assert_eq!(result.warnings[0].property_wire(), Some(key));
                }
                assert_eq!(prop(batch.file(), path, good.0).as_deref(), Some(good.1));
            }
        }
    }
    for (path, key, value) in [
        (level, "format", "nonsense"),
        (level, "start", "-1"),
        (level, "start", "32768"),
        (level, "suff", "comma"),
        (level, "indent", "40000"),
        (level, "hanging", "-1"),
        (level, "justification", "middle"),
        (level, "size", "huge"),
        (level, "color", "reddish"),
        (level, "bold", "maybe"),
        (level, "font", ""),
        (level, "lvlRestart", "x"),
        (list, "type", "x"),
        (list, "name", ""),
    ] {
        let error = base
            .set(path, Props::from_wire([(key, value)]))
            .unwrap_err();
        assert_eq!(error.code(), Code::InvalidValue, "{key} {error}");
        assert_eq!(error.property_wire(), Some(key), "{key}");
    }
    for (path, first, second) in [
        (level, ("format", "decimal"), ("Format", "upperRoman")),
        (level, ("Format", "upperRoman"), ("format", "decimal")),
    ] {
        let error = base
            .set(path, Props::from_wire([first, second]))
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some(second.0));
    }
}

#[test]
fn an_instance_names_a_definition_or_describes_one() {
    let base = add(&blank(), "/numbering", "abstractNum", &[]);
    let refuse = |props: &[(&'static str, &str)]| {
        let mut node = NewNode::wire("num");
        for (key, value) in props {
            node = node.prop(Key::wire(*key), *value);
        }
        let error = base.add("/numbering", node).unwrap_err();
        (error.code(), error.property_wire().map(str::to_owned))
    };
    let key = |key: &str| Some(key.to_owned());
    assert_eq!(refuse(&[]), (Code::MissingProperty, key("abstractNumId")));
    assert_eq!(
        refuse(&[("abstractNumId", "0"), ("format", "decimal")]),
        (Code::InvalidArgument, key("abstractNumId"))
    );
    assert_eq!(
        refuse(&[("abstractNumId", "7")]),
        (Code::InvalidValue, key("abstractNumId"))
    );
    assert_eq!(
        refuse(&[("type", "singleLevel"), ("startOverride.3", "7")]),
        (Code::UnsupportedProperty, key("startOverride.3"))
    );
    let own = add(
        &base,
        "/numbering",
        "num",
        &[("format", "bullet"), ("startOverride.1", "9")],
    );
    assert_eq!(
        prop(&own, "/numbering/num[1]", "abstractNumId").as_deref(),
        Some("1")
    );
    assert_eq!(
        prop(&own, "/numbering/num[1]", "startOverride.1").as_deref(),
        Some("9")
    );
    replayed(&own);
}

#[test]
fn a_group_reports_the_item_that_fails() {
    let commands = items(
        r#"[{"command":"add","parent":"/numbering","type":"abstractNum","props":{"name":"A"}},
           {"command":"add","parent":"/numbering","type":"num","props":{"abstractNumId":0}},
           {"command":"set","path":"/numbering/abstractNum[1]/level[1]","props":{"lvlText":"%2"}},
           {"command":"set","path":"/numbering/abstractNum[1]/level[1]","props":{"lvlText":"%1)"}}]"#,
    );
    let error = blank().batch(&commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(2), "{error}");
    assert_eq!(error.property_wire(), Some("lvlText"));
    let kept = blank().batch(&commands, BatchMode::BestEffort).unwrap();
    let level = "/numbering/abstractNum[1]/level[1]";
    assert_eq!(prop(kept.file(), level, "lvlText").as_deref(), Some("%1)"));
    assert_eq!(
        prop(kept.file(), "/numbering", "numCount").as_deref(),
        Some("1")
    );
}

#[test]
fn a_paragraph_list_stays_apart_from_the_list_of_its_style() {
    use litchi_doc::writer::{
        ListFormatOverride, ListLevel, ListStructure, NumberFormat, StyleDefinition,
    };
    use litchi_doc::{Builder, CharacterFormatting, ParagraphFormatting, StyleKind};
    let mut writer = Builder::new();
    let mut list = ListStructure::new(43);
    list.add_level(ListLevel::new(3, NumberFormat::Arabic));
    writer.add_list(list);
    writer.add_list_override(ListFormatOverride::new(43, 1));
    // sprmPIlvl 0 and sprmPIlfo 1.
    let layout = vec![0x0a, 0x26, 0, 0x0b, 0x46, 1, 0];
    let style = StyleDefinition::new(StyleKind::Paragraph, "Steps")
        .with_base_style(0)
        .with_property_sets(vec![layout, Vec::new()]);
    let index = writer.add_style(style).unwrap();
    for text in ["A", "B", "C", "D"] {
        let format = ParagraphFormatting {
            style_index: Some(index),
            ..Default::default()
        };
        writer
            .add_paragraph_with_format(text, CharacterFormatting::default(), format)
            .unwrap();
    }
    let file = open_bytes(writer.build().unwrap().to_bytes().unwrap()).unwrap();
    assert_eq!(labels(&file), ["3.", "4.", "5.", "6."]);
    let set = |file: &File, path: &str, key: &'static str, value: &'static str| {
        file.set(path, Props::from_wire([(key, value)])).unwrap()
    };
    // A start on one paragraph gives it an own list.
    let own = set(&file, "/body/p[2]", "start", "20");
    assert_eq!(labels(&own), ["3.", "20.", "4.", "5."]);
    // The style changes in between without an effect on either list.
    let own = set(&own, "/styles/Steps", "bold", "true");
    assert_eq!(labels(&own), ["3.", "20.", "4.", "5."]);
    // A new instance of the definition of the style does not number the
    // paragraphs of the style anew before one of them uses it.
    let instance = add(
        &own,
        "/numbering",
        "num",
        &[("abstractNumId", "0"), ("start", "30")],
    );
    assert_eq!(labels(&instance), labels(&own));
    let number = prop(&instance, "/numbering", "numCount").unwrap();
    let node = Props::from_wire([("numId", number.as_str())]);
    let joined = instance.set("/body/p[4]", node).unwrap();
    assert_eq!(labels(&joined), ["3.", "20.", "4.", "30."]);
    let unlinked = joined.remove("/numbering/num[1]").unwrap();
    assert_eq!(labels(&unlinked), ["", "20.", "", "30."]);
    let unlinked = joined.remove(LIST).unwrap();
    assert_eq!(labels(&unlinked), ["", "20.", "", ""]);
    // Without a list of its own, the paragraph shows none, not the one of
    // its style.
    let none = set(&joined, "/body/p[2]", "listStyle", "none");
    assert_eq!(labels(&none), ["3.", "", "4.", "30."]);
    assert_eq!(labels(&replayed(&none)), labels(&none));
}

#[test]
fn a_dump_keeps_the_lists_in_use_when_not_all_fit() {
    let mut commands = Vec::new();
    for (key, value) in [("format", "upperRoman"), ("level1.text", "%2)")] {
        for _ in 0..2045 {
            let mut item = BatchItem::new("add");
            item.parent = Some("/numbering".into());
            item.kind = Some("abstractNum".into());
            item.props = Some(Props::from_wire([
                (key, value),
                ("level2.text", "%3)"),
                ("level3.text", "%4)"),
            ]));
            commands.push(item);
        }
    }
    let mut item = BatchItem::new("add");
    item.parent = Some("/numbering".into());
    item.kind = Some("num".into());
    item.props = Some(Props::from_wire([("abstractNumId", "7")]));
    commands.push(item);
    let file = blank().batch(&commands, BatchMode::Atomic).unwrap();
    let file = (file.file())
        .set(
            "/body/p[1]",
            Props::from_wire([("numId", "1"), ("text", "A")]),
        )
        .unwrap();
    assert_eq!(labels(&file), ["I."]);
    let dump = file.dump().unwrap();
    assert!(
        dump.warnings()
            .iter()
            .any(|w| w.property_wire() == Some("abstractNum"))
    );
    let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(labels(replay.file()), ["I."]);
    assert_eq!(
        prop(replay.file(), "/numbering", "abstractNumCount").as_deref(),
        Some("1")
    );
}

#[test]
fn restarting_after_every_upper_level_uses_words_default_encoding() {
    let base = add(&blank(), "/numbering", "num", &[("name", "Steps")]);
    for depth in 1..=8 {
        let path = format!("/numbering/abstractNum[1]/level[{}]", depth + 1);
        let reset = Props::from_wire([("lvlRestart", depth.to_string())]);
        let same = base.set(path.as_str(), reset.clone()).unwrap();
        assert!(same.to_bytes().unwrap() == base.to_bytes().unwrap());
        let never = base
            .set(path.as_str(), Props::from_wire([("lvlRestart", "0")]))
            .unwrap();
        assert_eq!(prop(&never, &path, "lvlRestart").as_deref(), Some("0"));
        let restored = never.set(path.as_str(), reset).unwrap();
        assert_eq!(prop(&restored, &path, "lvlRestart"), None);
        assert_eq!(
            restored.dump().unwrap().items(),
            base.dump().unwrap().items()
        );
    }
    let commands = items(
        r#"[
        {"command":"set","path":"/numbering/abstractNum[1]/level[2]","props":{"lvlRestart":0}},
        {"command":"set","path":"/numbering/abstractNum[1]/level[2]","props":{"lvlRestart":1,"lvlText":"%1-%2)"}},
        {"command":"set","path":"/body/p[1]","props":{"numId":1,"text":"First"}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Nested","numId":1,"numLevel":1}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Second","numId":1,"numLevel":0}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Restarted","numId":1,"numLevel":1}}
    ]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let saved = base.batch(&commands, mode).unwrap();
        assert_eq!(
            prop(
                saved.file(),
                "/numbering/abstractNum[1]/level[2]",
                "lvlRestart"
            ),
            None
        );
        assert_eq!(
            labels(&replayed(saved.file())),
            ["1.", "1-a)", "2.", "2-a)"]
        );
        let original = saved.patch().inverse().apply(saved.file()).unwrap();
        assert!(original.to_bytes().unwrap() == base.to_bytes().unwrap());
    }
}

#[test]
fn removing_lists_renumbers_survivors_and_undo_restores_the_snapshot() {
    let setup = items(
        r#"[
        {"command":"add","parent":"/numbering","type":"abstractNum","props":{"name":"Gone"}},
        {"command":"add","parent":"/numbering","type":"abstractNum","props":{"name":"Kept"}},
        {"command":"add","parent":"/numbering","type":"num","props":{"abstractNumId":0}},
        {"command":"add","parent":"/numbering","type":"num","props":{"abstractNumId":1,"start":12}},
        {"command":"add","parent":"/numbering","type":"num","props":{"abstractNumId":0,"start":3}},
        {"command":"add","parent":"/numbering","type":"num","props":{"abstractNumId":1,"start":26}},
        {"command":"set","path":"/body/p[1]","props":{"text":"One","numId":1}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Two","numId":2}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Three","numId":3}},
        {"command":"add","parent":"/body","type":"p","props":{"text":"Four","numId":4}}
    ]"#,
    );
    let initial = blank().batch(&setup, BatchMode::Atomic).unwrap();
    let file = initial.file();
    assert_eq!(labels(file), ["1.", "12.", "3.", "26."]);
    let one = file.remove("/numbering/num[1]").unwrap();
    assert_eq!(labels(&one), ["", "12.", "3.", "26."]);
    assert_eq!(prop(&one, "/body/p[4]", "numId").as_deref(), Some("3"));
    let both = file.remove(LIST).unwrap();
    assert_eq!(labels(&both), ["", "12.", "", "26."]);
    assert_eq!(prop(&both, LIST, "name").as_deref(), Some("Kept"));
    assert_eq!(
        prop(&both, "/numbering/num[2]", "abstractNumId").as_deref(),
        Some("0")
    );
    assert_eq!(labels(&replayed(&both)), labels(&both));
    let remove = items(
        r#"[
        {"command":"remove","path":"/numbering/abstractNum[1]"},
        {"command":"remove","path":"/numbering/num[1]"},
        {"command":"add","parent":"/numbering","type":"num","props":{"abstractNumId":0,"start":8}},
        {"command":"set","path":"/body/p[2]","props":{"numId":2}}
    ]"#,
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file.batch(&remove, mode).unwrap();
        assert_eq!(labels(result.file()), ["", "8.", "", "26."]);
        let restored = result.patch().inverse().apply(result.file()).unwrap();
        assert!(restored.to_bytes().unwrap() == file.to_bytes().unwrap());
    }
    let empty = both.remove(LIST).unwrap();
    assert_eq!(labels(&empty), ["", "", "", ""]);
    assert_eq!(prop(&empty, "/numbering", "numCount").as_deref(), Some("0"));
}

#[test]
fn removing_a_word_definition_follows_the_list_id_and_preserves_template_codes() {
    let source = include_bytes!("../../../test-data/ole/doc/Lists.doc");
    let file = open_bytes(source.to_vec()).unwrap();
    let before = labels(&file);
    let removed = file.remove("/numbering/abstractNum[3]").unwrap();
    let mut expected = before.clone();
    expected[6..9].fill(String::new());
    assert_eq!(labels(&removed), expected);
    assert_eq!(
        prop(&removed, "/numbering", "numCount").as_deref(),
        Some("4")
    );
    let original = Package::from_bytes(source).unwrap();
    let mut codes = original
        .document()
        .list_templates()
        .unwrap()
        .entries()
        .to_vec();
    codes.remove(2);
    let saved = Package::from_bytes(&removed.to_bytes().unwrap()).unwrap();
    assert_eq!(saved.document().list_templates().unwrap().entries(), codes);
    let instance = file.remove("/numbering/num[2]").unwrap();
    assert_eq!(labels(&instance), expected);
    assert_eq!(
        prop(&instance, "/numbering", "abstractNumCount").as_deref(),
        Some("5")
    );
}

#[test]
fn removing_unused_lists_checks_the_staged_positions() {
    let file = open_bytes(include_bytes!("../../../test-data/ole/doc/Lists.doc").to_vec()).unwrap();
    let commands = items(
        r#"[
        {"command":"add","parent":"/numbering","type":"num","props":{"name":"Temporary"}},
        {"command":"remove","path":"/numbering/num[6]"},
        {"command":"remove","path":"/numbering/num[6]"},
        {"command":"remove","path":"/numbering/abstractNum[6]"}
    ]"#,
    );
    let error = file.batch(&commands, BatchMode::Atomic).unwrap_err();
    assert_eq!(error.item(), Some(2));
    assert_eq!(error.code(), Code::PathNotFound);
    let result = file.batch(&commands, BatchMode::BestEffort).unwrap();
    assert_eq!(labels(result.file()), labels(&file));
    for key in ["numCount", "abstractNumCount"] {
        assert_eq!(prop(result.file(), "/numbering", key).as_deref(), Some("5"));
    }
    let restored = result.patch().inverse().apply(result.file()).unwrap();
    assert!(restored.to_bytes().unwrap() == file.to_bytes().unwrap());
}

#[test]
fn a_zero_style_index_in_no_list_survives_instance_removal() {
    let source = include_bytes!("../../../test-data/ole/doc/FloatingPictures.doc");
    let original = Package::from_bytes(source).unwrap();
    let file = open_bytes(source.to_vec()).unwrap();
    let removed = file.remove("/numbering/num[1]").unwrap();
    let saved = Package::from_bytes(&removed.to_bytes().unwrap()).unwrap();
    assert_eq!(
        prop(&removed, "/numbering", "numCount").as_deref(),
        Some("3")
    );
    assert_eq!(
        original.document().stylesheet().unwrap().get(12),
        saved.document().stylesheet().unwrap().get(12)
    );
}

#[test]
fn repeated_template_codes_do_not_block_removing_one_definition() {
    let source = include_bytes!("../../../test-data/govdocs1/doc/828223.doc");
    let file = open_bytes(source.to_vec()).unwrap();
    let removed = file.remove("/numbering/abstractNum[1]").unwrap();
    assert_eq!(
        prop(&removed, "/numbering", "abstractNumCount").as_deref(),
        Some("12")
    );
    assert_eq!(
        prop(&removed, "/numbering", "numCount").as_deref(),
        Some("12")
    );
}

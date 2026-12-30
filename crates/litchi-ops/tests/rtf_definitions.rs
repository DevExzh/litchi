//! RTF stylesheet and numbering edits.
#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::{BatchMode, File, Key, NewNode, Props, batch, create, open_bytes, props};

fn value(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("{path} has no {key}"))
        .to_string()
}

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    let mut result = None;
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let other = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap()
            .into_file();
        assert_eq!(other.text().unwrap(), file.text().unwrap());
        result = Some(other);
    }
    result.unwrap()
}

#[test]
fn named_styles_and_direct_formatting() {
    let commands=batch::from_bytes(br#"[
        {"command":"add","parent":"/styles","type":"style","props":{"name":"Display","align":"right","indent":"8pt","size":"16pt","bold":true}},
        {"command":"add","parent":"/styles","type":"style","props":{"name":"Emphasis","type":"character","italic":true,"color":"118833"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"style":"Display","text":"Alpha"}},
        {"command":"add","parent":"/body","type":"paragraph","props":{"text":"Beta"}},
        {"command":"set","path":"/body/p[2]/r[1]","props":{"rStyle":"Emphasis"}},
        {"command":"set","path":"/styles/Display","props":{"name":"New name","keepNext":true,"spaceAfter":"7pt"}}
    ]"#,&Default::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let original = create(FileFormat::Rtf).unwrap();
        let changed = original.batch(&commands, mode).unwrap().into_file();
        let file = open_bytes(changed.to_bytes().unwrap()).unwrap();
        assert_eq!(value(&file, "/styles/New name", "keepNext"), "true");
        assert_eq!(value(&file, "/styles/New name", "spaceAfter"), "7pt");
        assert_eq!(value(&file, "/body/p[1]", "style"), "New name");
        assert_eq!(value(&file, "/body/p[1]", "indent"), "8pt");
        assert_eq!(value(&file, "/body/p[2]/r[1]", "rStyle"), "Emphasis");
        assert_eq!(value(&file, "/body/p[2]/r[1]", "italic"), "true");
        let replayed = replay(&file);
        assert_eq!(value(&replayed, "/body/p[1]", "style"), "New name");
        assert_eq!(value(&replayed, "/body/p[2]/r[1]", "rStyle"), "Emphasis");
        assert_eq!(value(&replayed, "/styles/Emphasis", "italic"), "true");
        let remove = file.edit(|edit| edit.remove("/styles/New name")).unwrap();
        assert_eq!(
            remove
                .patch()
                .inverse()
                .apply(remove.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        assert_eq!(value(remove.file(), "/body/p[1]", "align"), "right");
        assert_eq!(value(remove.file(), "/body/p[1]/r[1]", "bold"), "true");
        assert!(remove.file().get("/styles/New name").is_err());
        let plain = remove.file().remove("/styles/Emphasis").unwrap();
        assert_eq!(value(&plain, "/body/p[2]/r[1]", "italic"), "true");
    }
}

#[test]
fn style_changes_are_local_and_order_independent() {
    let input=br"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\*\cs1\additive\b\i Ink;}}{\*\vendor keep}\pard Alpha\par Beta\par}";
    let f = open_bytes(input.as_slice()).unwrap();
    for props in [
        props! {Key::wire("rStyle")=>"Ink",Key::wire("bold")=>false},
        props! {Key::wire("bold")=>false,Key::wire("rStyle")=>"Ink"},
    ] {
        let path = "/body/p[1]/r[1]";
        let edited = f.set(path, props).unwrap();
        assert_eq!(value(&edited, path, "bold"), "false");
        assert_eq!(value(&edited, path, "italic"), "true");
        assert_eq!(value(&edited, "/body/p[2]/r[1]", "italic"), "false");
        let renamed = edited
            .set("/styles/Ink", Props::from_wire([("name", "Blue Ink")]))
            .unwrap();
        assert_eq!(value(&renamed, path, "rStyle"), "Blue Ink");
        let bytes = renamed.to_bytes().unwrap();
        assert!(String::from_utf8_lossy(&bytes).contains(r"{\*\vendor keep}"));
        assert_eq!(
            bytes,
            renamed
                .set(path, Props::from_wire([("rStyle", "Blue Ink")]))
                .unwrap()
                .to_bytes()
                .unwrap()
        );
    }
}

#[test]
fn add_style_to_existing_word_file() {
    let file = open_bytes(
        include_bytes!("../../../test-data/microsoft-office/word/word-rtf-minimal.rtf").as_slice(),
    )
    .unwrap();
    let change = file
        .add(
            "/styles",
            NewNode::wire("style")
                .prop(Key::wire("name"), "Blue Heading")
                .prop(Key::wire("align"), "center"),
        )
        .unwrap();
    assert_eq!(
        value(&change.file, "/styles/Blue Heading", "align"),
        "center"
    );
}

#[test]
fn additional_style_controls_reach_runs() {
    let input=br"{\rtf1{\colortbl;\red255;}{\stylesheet{\s1\outl\highlight1\ulc1\shad Heading;}{\s2\sbasedon1 Child;}}\pard Test\par}";
    let file = open_bytes(input.as_slice())
        .unwrap()
        .set("/body/p[1]", Props::from_wire([("style", "Child")]))
        .unwrap();
    for key in ["outline", "shadow", "highlight", "underline.color"] {
        assert_eq!(
            value(&file, "/body/p[1]/r[1]", key),
            value(&file, "/styles/Child", key)
        );
    }
}

#[test]
fn warn_retries_only_representable_properties() {
    use litchi_ops::batch::{Options, Unsupported};
    let f = open_bytes(
        br"{\rtf1{\stylesheet{\s1 Base;}{\*\cs3\additive Ink;}}\pard Text\par}".as_slice(),
    )
    .unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    for (path, key, value_) in [
        ("/styles/Ink", "aLiGn", "right"),
        ("/styles/Ink", "nAmE", "Base"),
        ("/styles/Ink", "HiGhLiGhT", "#FF000088"),
        ("/styles/Ink", "UnDeRLine.color", "#FF000088"),
        ("/styles/Ink", "FoNt", "bad;name"),
        ("/body/p[1]/r[1]", "RsTyLe", "Missing"),
    ] {
        let mut item = litchi_ops::BatchItem::new("set");
        item.path = Some(path.into());
        item.props = Some(Props::from_wire([(key, value_), ("italic", "true")]));
        let applied = f.apply_with(&item, &options).unwrap();
        assert_eq!(applied.value().warnings[0].property_wire(), Some(key));
        assert_eq!(value(applied.file(), path, "italic"), "true");
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = f.batch_with([&item], &options.mode(mode)).unwrap();
            assert_eq!(value(batch.file(), path, "italic"), "true");
        }
    }
}

#[test]
fn list_levels_instances_and_unused_removal() {
    let commands=batch::from_bytes(br#"[
      {"command":"add","type":"abstractNum","parent":"/numbering","props":{"start":3,"format":"upperRoman","text":"%1)"}},
      {"command":"add","type":"num","parent":"/numbering","props":{"abstractNumId":1}},
      {"command":"add","type":"paragraph","parent":"/body","props":{"text":"Alpha","numId":1}},
      {"command":"set","path":"/numbering/abstractNum[1]/level[1]","props":{"start":4,"numFmt":"lowerLetter","lvlText":"(%1)","indent":1080}},
      {"command":"set","path":"/numbering/num[1]","props":{"start":7}}
    ]"#,&Default::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let blank = create(FileFormat::Rtf).unwrap();
        let batch = blank.batch(&commands, mode).unwrap();
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            blank.to_bytes().unwrap()
        );
        let f = batch.into_file();
        let path = "/numbering/abstractNum[1]/level[1]";
        for file in [&f, &replay(&f)] {
            for (k, v) in [
                ("numFmt", "lowerLetter"),
                ("start", "4"),
                ("indent", "1080"),
            ] {
                assert_eq!(value(file, path, k), v);
                assert_eq!(
                    file.to_bytes().unwrap(),
                    file.set(path, Props::from_wire([(k, v)]))
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                );
            }
            assert_eq!(value(file, "/body/p[1]", "start"), "7");
            assert!(file.remove("/numbering/num[1]").is_err());
            assert!(file.remove("/numbering/abstractNum[1]").is_err());
            let detached = file
                .set("/body/p[1]", Props::from_wire([("listStyle", "none")]))
                .unwrap();
            let removed = detached
                .remove("/numbering/num[1]")
                .unwrap_or_else(|e| panic!("{e}"))
                .remove("/numbering/abstractNum[1]")
                .unwrap();
            assert!(removed.get(path).is_err());
        }
    }
}

#[test]
fn existing_list_and_vendor_content_survive() {
    let input = include_bytes!(
        "../../../test-data/libreoffice-core/sw/qa/extras/rtfexport/data/tdf167569.rtf"
    );
    let original = open_bytes(input.as_slice()).unwrap();
    let path = "/numbering/abstractNum[1]/level[1]";
    for props in [
        Props::from_wire([("numFmt", "decimal"), ("lvlText", "%1."), ("start", "5")]),
        Props::from_wire([("lvlText", "%1."), ("start", "5"), ("numFmt", "decimal")]),
    ] {
        let change = original.edit(|e| e.set(path, props)).unwrap();
        let out = change.file();
        assert_eq!(value(out, path, "numFmt"), "decimal");
        assert_eq!(value(out, "/body/p[1]", "start"), "5");
        assert_eq!(
            change
                .patch()
                .inverse()
                .apply(out)
                .unwrap()
                .to_bytes()
                .unwrap(),
            input
        );
        assert!(String::from_utf8_lossy(&out.to_bytes().unwrap()).contains(r"\pnseclvl1\pnucrm"));
    }
}

#[test]
fn inherited_defaults_are_not_frozen_or_ignored() {
    let src = br"{\rtf1{\stylesheet{\s1\qc\b\li360 Base;}{\s2\sbasedon1 Child;}}\pard Text\par}";
    let f = open_bytes(src.as_slice()).unwrap();
    assert_eq!(f.set("/styles/Child",props!{Key::wire("align")=>"center",Key::wire("bold")=>true,Key::wire("indent")=>"18pt"}).unwrap().to_bytes().unwrap(),src);
    for (key, old, new) in [
        ("align", "center", "left"),
        ("bold", "true", "false"),
        ("indent", "18pt", "0pt"),
    ] {
        let path = "/styles/Child";
        let set = |v| Props::from_wire([(key, v)]);
        assert_eq!(f.set(path, set(old)).unwrap().to_bytes().unwrap(), src);
        let changed = f.set(path, set(new)).unwrap();
        assert_eq!(value(&changed, path, key), new);
        assert_eq!(
            changed.set(path, set(new)).unwrap().to_bytes().unwrap(),
            changed.to_bytes().unwrap()
        );
    }
}

#[test]
fn replay_groups_styled_body_paragraphs() {
    let mut bytes = String::from(r"{\rtf1\ansi{\stylesheet{\s1\b Display;}}");
    bytes.push_str(&r"{\pard\s1\b paragraph\par}".repeat(700));
    bytes.push('}');
    let f = open_bytes(bytes.as_bytes()).unwrap();
    let dump = f.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Rtf)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(replay.diagnostics().commits(), 2);
        assert_eq!(replay.file().text().unwrap(), f.text().unwrap());
        assert_eq!(value(replay.file(), "/body/p[700]", "style"), "Display");
    }
}

#[test]
fn a_missing_override_does_not_make_a_matching_list_safe_to_delete() {
    let bytes=br"{\rtf1{\*\listtable{\list{\listlevel\levelnfc0\levelstartat1{\leveltext\'02\'00.;}{\levelnumbers\'01;}}\listid1}}\pard\ls1 Alpha\par}";
    let file = open_bytes(bytes.as_slice()).unwrap();
    let err = file.remove("/numbering/abstractNum[1]").unwrap_err();
    assert!(err.message().contains("detach"));
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn editing_a_label_keeps_words_template_id() {
    let src = include_bytes!("../../../test-data/rtf/cjklist12.rtf");
    let f = open_bytes(src.as_slice()).unwrap();
    let path = "/numbering/abstractNum[1]/level[1]";
    let g = f
        .set(path, Props::from_wire([("lvlText", "(%1)")]))
        .unwrap();
    let bytes = g.to_bytes().unwrap();
    assert!(String::from_utf8_lossy(&bytes).contains(r"\leveltemplateid1096838384\'03(\'00);"));
    assert_eq!(
        g.set(path, Props::from_wire([("lvlText", "(%1)")]))
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn changing_a_style_never_resets_unrelated_inheritance() {
    let file=open_bytes(br"{\rtf1{\stylesheet{\s0\qc Base;}{\s1\sbasedon0\tqr\tx720\brdrt\brdrs\brdrw10\contextualspace{\*\extension intact} Demo;}}\pard Text\par}".as_slice()).unwrap();
    let f=file.set("/styles/Demo",props!{Key::wire("tabs")=>"1440",Key::wire("border.top")=>"double;8;;0",Key::wire("contextualSpacing")=>false}).unwrap();
    assert_eq!(value(&f, "/styles/Demo", "align"), "center");
    assert_eq!(value(&f, "/styles/Demo", "border.top"), "double;8;;0");
    assert_eq!(value(&f, "/styles/Demo", "tabs"), "1440");
    assert!(String::from_utf8_lossy(&f.to_bytes().unwrap()).contains(r"{\*\extension intact}"));
}

#[test]
fn switching_styles_in_one_batch_restores_the_first_style() {
    let source =
        br"{\rtf1{\stylesheet{\*\cs2\additive\i Ink;}{\*\cs3\additive\b Strong;}}\pard Alpha\par}";
    let path = "/body/p[1]/r[1]";
    let f = open_bytes(source.as_slice())
        .unwrap()
        .set(path, Props::from_wire([("rStyle", "Ink")]))
        .unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let items = ["Strong", "Ink"].map(|name| {
            let mut change = litchi_ops::BatchItem::new("set");
            change.path = Some(path.into());
            change.props = Some(Props::from_wire([("rStyle", name)]));
            change
        });
        let edited = f.batch(items, mode).unwrap().into_file();
        assert_eq!(value(&edited, path, "rStyle"), "Ink");
        assert_eq!(value(&edited, path, "italic"), "true");
        assert_eq!(value(&edited, path, "bold"), "false");
    }
}

#[test]
fn unicode_style_names_use_word_style_escapes() {
    for page in [1251, 1252] {
        let f = open_bytes(format!(r"{{\rtf1\ansi\ansicpg{page}\uc2\pard Body\par}}").as_bytes())
            .unwrap();
        let f = f
            .add(
                "/styles",
                NewNode::wire("style").prop(Key::wire("name"), "Überschrift 日本"),
            )
            .unwrap()
            .file;
        let bytes = f.to_bytes().unwrap();
        assert!(
            String::from_utf8_lossy(&bytes).contains(r"\uc0 \u220 berschrift \u26085 \u26412 ;")
        );
        let edit = f
            .edit(|e| {
                e.set(
                    "/styles/Überschrift 日本",
                    Props::from_wire([("name", "Стиль é😀")]),
                )
            })
            .unwrap();
        let bytes = edit.file().to_bytes().unwrap();
        assert!(String::from_utf8_lossy(&bytes).contains(r"\u233 \u-10179 \u-8704 ;"));
        assert_eq!(
            value(&open_bytes(bytes).unwrap(), "/styles/Стиль é😀", "name"),
            "Стиль é😀"
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            f.to_bytes().unwrap()
        );
    }
}

#[test]
fn list_text_uses_utf16_offsets_and_no_word_text_controls() {
    let f = open_bytes(br"{\rtf1\ansi\ansicpg1251\pard Body\par}".as_slice()).unwrap();
    let f = f
        .add(
            "/numbering",
            NewNode::wire("abstractNum").prop(Key::wire("text"), "第%1章"),
        )
        .unwrap()
        .file;
    let bytes = f.to_bytes().unwrap();
    assert!(String::from_utf8_lossy(&bytes).contains(r"\'03\uc0\u31532 \'00\u31456 ;"));
    let path = "/numbering/abstractNum[1]/level[1]";
    for (text, wire) in [
        ("“%1”", r"\u8220 \'00\u8221 "),
        ("{%1}", r"\u123 \'00\u125 "),
        ("é%1", r"\u233 \'00"),
        ("Глава %1.", r"\u1043 \u1083 \u1072 \u1074 \u1072  \'00."),
        ("😀%1", r"\u-10179 \u-8704 \'00;}{\levelnumbers\'03;}"),
    ] {
        let changed = f.set(path, Props::from_wire([("lvlText", text)])).unwrap();
        let bytes = changed.to_bytes().unwrap();
        assert!(String::from_utf8_lossy(&bytes).contains(wire), "{text}");
        assert_eq!(changed.text().unwrap(), f.text().unwrap());
    }
}

#[test]
fn level_placeholders_use_the_same_spelling_on_read_write_and_dump() {
    let f = create(FileFormat::Rtf)
        .unwrap()
        .add(
            "/numbering",
            NewNode::wire("abstractNum").prop(Key::wire("text"), "%1)"),
        )
        .unwrap()
        .file;
    let path = "/numbering/abstractNum[1]/level[2]";
    let f = f
        .set(path, Props::from_wire([("lvlText", "%1.%2)")]))
        .unwrap();
    assert_eq!(value(&f, path, "lvlText"), "%1.%2)");
    assert_eq!(
        value(&f, "/numbering/abstractNum[1]/level[1]", "lvlText"),
        "%1)"
    );
    let dump = serde_json::to_string(&f.dump().unwrap()).unwrap();
    assert!(!dump.contains(r"\u000"), "{dump}");
    assert_eq!(value(&replay(&f), path, "lvlText"), "%1.%2)");
}

#[test]
fn level_length_is_a_byte_even_on_a_cyrillic_code_page() {
    let f = open_bytes(br"{\rtf1\ansi\ansicpg1251\pard Test}".as_slice()).unwrap();
    let label = format!("{}%1", "a".repeat(127));
    let f = f
        .add(
            "/numbering",
            NewNode::wire("abstractNum").prop(Key::wire("text"), label.clone()),
        )
        .unwrap()
        .file;
    assert_eq!(
        value(&f, "/numbering/abstractNum[1]/level[1]", "lvlText"),
        label
    );
}

#[test]
fn setting_the_displayed_label_preserves_literal_percent_digits() {
    let source=br"{\rtf1{\*\listtable{\list{\listlevel\levelnfc0{\leveltext\'02%1;}{\levelnumbers;}}\listid1}}\pard Body}";
    let f = open_bytes(source.as_slice()).unwrap();
    let path = "/numbering/abstractNum[1]/level[1]";
    let text = value(&f, path, "lvlText");
    let g = f.set(path, Props::from_wire([("lvlText", text)])).unwrap();
    assert_eq!(g.to_bytes().unwrap(), source);
}

#[test]
fn empty_character_style_detaches_only_the_selected_run() {
    let f = open_bytes(
        br"{\rtf1{\stylesheet{\*\cs1\additive\b Ink;}}\pard{\cs1\b First}{\cs1\b\i Next}\par}"
            .as_slice(),
    )
    .unwrap();
    let path = "/body/p[1]/r[1]";
    let props = Props::from_wire([("rStyle", "")]);
    let edit = f.edit(|e| e.set(path, props.clone())).unwrap();
    let g = edit.file();
    assert!(
        g.get(path)
            .unwrap()
            .view()
            .format()
            .unwrap()
            .all(|p| p.key() != "rStyle")
    );
    assert_eq!(value(g, "/body/p[1]/r[2]", "rStyle"), "Ink");
    assert_eq!(
        g.set(path, props).unwrap().to_bytes().unwrap(),
        g.to_bytes().unwrap()
    );
    assert_eq!(
        edit.patch().inverse().apply(g).unwrap().to_bytes().unwrap(),
        f.to_bytes().unwrap()
    );
}

#[test]
fn clearing_a_run_style_keeps_explicit_formatting_in_either_order() {
    let f = open_bytes(
        br"{\rtf1{\stylesheet{\*\cs1\additive\b Ink;}}\pard{\cs1\b First} Plain\par}".as_slice(),
    )
    .unwrap();
    let path = "/body/p[1]/r[1]";
    for props in [
        props! {Key::wire("rStyle")=>"",Key::wire("bold")=>true},
        props! {Key::wire("bold")=>true,Key::wire("rStyle")=>""},
    ] {
        let g = f.set(path, props).unwrap();
        assert_eq!(value(&g, path, "bold"), "true");
        assert_eq!(value(&g, "/body/p[1]/r[2]", "bold"), "false");
    }
    assert_eq!(
        f.to_bytes().unwrap(),
        f.set("/body/p[1]/r[2]", Props::from_wire([("rStyle", "")]))
            .unwrap()
            .to_bytes()
            .unwrap()
    );
}

#[test]
fn explicit_numbering_uses_level_indent_unless_overridden() {
    let f = create(FileFormat::Rtf)
        .unwrap()
        .add(
            "/numbering",
            NewNode::wire("abstractNum").prop(Key::wire("indent"), 1440),
        )
        .unwrap()
        .file
        .add(
            "/numbering",
            NewNode::wire("num").prop(Key::wire("abstractNumId"), 1),
        )
        .unwrap()
        .file;
    let f = f
        .add(
            "/body",
            NewNode::wire("p")
                .prop(Key::wire("text"), "First")
                .prop(Key::wire("numId"), 1),
        )
        .unwrap()
        .file;
    assert_eq!(value(&f, "/body/p[1]", "indent"), "72pt");
    let f = f
        .add(
            "/body",
            NewNode::wire("p").prop(Key::wire("text"), "Second"),
        )
        .unwrap()
        .file;
    for props in [
        props! {Key::wire("indent")=>"0pt",Key::wire("numId")=>1},
        props! {Key::wire("numId")=>1,Key::wire("indent")=>"0pt"},
    ] {
        let g = f.set("/body/p[2]", props).unwrap();
        assert_eq!(value(&g, "/body/p[2]", "indent"), "0pt");
        assert_eq!(value(&replay(&g), "/body/p[2]", "indent"), "0pt");
    }
    let g = f
        .set("/body/p[2]", Props::from_wire([("numId", 1)]))
        .unwrap();
    let other = g
        .set("/body/p[2]", Props::from_wire([("numLevel", 2)]))
        .unwrap();
    assert_eq!(value(&other, "/body/p[2]", "indent"), "108pt");
    assert_eq!(value(&other, "/body/p[1]", "indent"), "72pt");
    let local = f
        .set("/body/p[2]", Props::from_wire([("indent", "11pt")]))
        .unwrap();
    let numbered = local
        .set("/body/p[2]", Props::from_wire([("numId", 1)]))
        .unwrap();
    assert_eq!(value(&numbered, "/body/p[2]", "indent"), "11pt");
    assert_eq!(value(&g, "/body/p[2]", "indent"), "72pt");
    let path = "/body/p[2]";
    assert_eq!(value(&g, path, "firstLineIndent"), "-18pt");
    let detached = g
        .set(path, Props::from_wire([("listStyle", "none")]))
        .unwrap();
    for key in ["indent", "firstLineIndent"] {
        assert_eq!(value(&detached, path, key), "0pt");
    }
    assert_eq!(value(&detached, "/body/p[1]", "firstLineIndent"), "-18pt");
    let local = numbered
        .set(path, Props::from_wire([("listStyle", "none")]))
        .unwrap();
    assert_eq!(value(&local, path, "indent"), "11pt");
    for props in [
        Props::from_wire([("numId", "1"), ("firstLineIndent", "0pt")]),
        Props::from_wire([("firstLineIndent", "0pt"), ("numId", "1")]),
    ] {
        let set = f.set(path, props).unwrap();
        assert_eq!(value(&set, path, "firstLineIndent"), "0pt");
        assert_eq!(value(&replay(&set), path, "firstLineIndent"), "0pt");
    }
}

#[test]
fn word_alternates_edit_only_the_unicode_entry_and_the_selected_label() {
    let src = concat!(
        r"{\rtf1\ansi{\upr{\stylesheet{\s1 Wrong;}}",
        r"{\*\ud\uc0{\stylesheet{\s1\b A{\uc1\u31456 ?};}{\s2 Other;}}}}",
        r"{\upr{\*\listtable}{\*\ud\uc0{\*\listtable{\list{\listlevel\levelnfc0",
        r"{\leveltext\leveltemplateid42\'03{\uc1\u31532 ?\'00\u31456 ?}{\*\vendor keep};}",
        r"{\levelnumbers\'02;}}\listid7}}}}",
        r"{\*\listoverridetable{\listoverride\listid7\listoverridecount0\ls1}}",
        r"\pard\s1\ls1 Text\par}"
    );
    let f = open_bytes(src.as_bytes()).unwrap();
    let path = "/numbering/abstractNum[1]/level[1]";
    assert_eq!(value(&f, path, "lvlText"), "第%1章");
    assert_eq!(value(&f, "/body/p[1]", "style"), "A章");
    for (target, key, expected, new) in [
        ("/styles/A章", "name", "A章", "Ж"),
        (path, "lvlText", "第%1章", "(%1)"),
    ] {
        let same = f.set(target, Props::from_wire([(key, expected)])).unwrap();
        assert_eq!(same.to_bytes().unwrap(), src.as_bytes());
        let change = f
            .edit(|e| e.set(target, Props::from_wire([(key, new)])))
            .unwrap();
        let edited = change.file();
        let bytes = edited.to_bytes().unwrap();
        if key == "name" {
            assert_eq!(
                bytes,
                src.replace(r"A{\uc1\u31456 ?}", r"\uc0 \u1046 ").as_bytes()
            );
            assert_eq!(value(edited, "/body/p[1]", "style"), new);
        } else {
            assert_eq!(value(edited, path, key), new);
            let out = String::from_utf8_lossy(&bytes);
            assert!(
                out.contains(r"\leveltemplateid42\'03(\'00);{\*\vendor keep}"),
                "{out}"
            );
            assert!(!out.contains(r"\u31532"));
        }
        assert_eq!(
            change
                .patch()
                .inverse()
                .apply(edited)
                .unwrap()
                .to_bytes()
                .unwrap(),
            src.as_bytes()
        );
    }
    let added = f
        .add(
            "/styles",
            NewNode::wire("style").prop(Key::wire("name"), "新增"),
        )
        .unwrap()
        .file;
    assert_eq!(value(&added, "/styles/新增", "name"), "新增");
    assert_eq!(value(&replay(&f), path, "lvlText"), "第%1章");
}

#[test]
fn override_a_numbered_word_paragraph_then_detach_it() {
    let src = include_bytes!("../../../test-data/microsoft-office/word/word-rtf-minimal.rtf");
    let file = open_bytes(src.as_slice()).unwrap();
    let path = "/body/p[1]";
    let file = file
        .add(
            "/numbering",
            NewNode::wire("abstractNum").prop(Key::wire("id"), 12),
        )
        .unwrap()
        .file
        .add(
            "/numbering",
            NewNode::wire("num")
                .prop(Key::wire("abstractNumId"), 12)
                .prop(Key::wire("id"), 9),
        )
        .unwrap()
        .file;
    let bound = file.set(path, Props::from_wire([("numId", "9")])).unwrap();
    assert_eq!(value(&bound, path, "firstLineIndent"), "-18pt");
    let local = bound
        .set(path, Props::from_wire([("firstLineIndent", "6pt")]))
        .unwrap();
    let detached = local
        .set(path, Props::from_wire([("listStyle", "none")]))
        .unwrap();
    assert_eq!(value(&detached, path, "firstLineIndent"), "6pt");
    assert_eq!(value(&detached, path, "indent"), "0pt");
    assert_eq!(detached.text().unwrap(), file.text().unwrap());
}

#[test]
fn escaped_semicolons_survive_style_rename_and_replay() {
    let input = br"{\rtf1\ansi{\stylesheet{\s0 Normal;}{\s1 A\'3bB;}}\s1 Body\par}";
    let file = open_bytes(input.as_slice()).unwrap();
    assert_eq!(value(&file, "/body/p[1]", "style"), "A;B");
    let updated = file
        .set("/styles/A;B", Props::from_wire([("name", "Q;R")]))
        .unwrap();
    assert!(String::from_utf8_lossy(&updated.to_bytes().unwrap()).contains(r"Q\'3bR;"));
    assert_eq!(value(&replay(&updated), "/body/p[1]", "style"), "Q;R");
}

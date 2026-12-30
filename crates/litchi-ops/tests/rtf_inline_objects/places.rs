//! Where objects go: around text, beside tables and in Word's nested groups.

use super::{LINK, P, PNG, item, property};
use litchi_core::FileFormat;

use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, open_bytes};

/// Two fields in cells and a cell of two paragraphs. The empty paragraph
/// following the table is the second body paragraph.
const TABLE: &[u8] = br"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}\pard One\par
\trowd\cellx3000\cellx6000\pard\intbl {\field{\*\fldinst PAGE}{\fldrslt 1}}A\par B\cell {\field{\*\fldinst DATE}{\fldrslt d}}\cell\row
\pard\par\pard Two{\field{\*\fldinst TIME}{\fldrslt t}}\par Three\par}";

fn at(path: &str, start: bool, mut item: BatchItem<'static>) -> BatchItem<'static> {
    item.parent = Some(path.to_owned().into());
    item.index = start.then_some(0);
    item
}

fn replay(file: &File) -> File {
    let dump = file.dump().unwrap();
    assert!(dump.warnings().is_empty(), "{:?}", dump.warnings());
    let blank = litchi_ops::create(FileFormat::Rtf).unwrap();
    let result = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    result.file().clone()
}

#[test]
fn paths_count_fields_in_cells_and_paragraphs_skip_the_table() {
    let file = open_bytes(TABLE).unwrap();
    for (p, start, field, order) in [
        (1, false, "/field[1]", "XPAGE,DATE,TIME"),
        (2, true, "/field[3]", "PAGE,DATE,XTIME"),
        (2, false, "/field[3]", "PAGE,DATE,XTIME"),
        (3, true, "/field[3]", "PAGE,DATE,XTIME"),
        (3, false, "/field[4]", "PAGE,DATE,TIME,X"),
        (4, true, "/field[4]", "PAGE,DATE,TIME,X"),
    ] {
        let path = format!("/body/p[{p}]");
        let props = [("instruction", "X"), ("text", "new")];
        let commit = file.apply(at(&path, start, item("field", &props))).unwrap();
        assert_eq!(commit.value().path.as_ref().unwrap().to_string(), field);
        let next = commit.file();
        assert_eq!(property(next, field, "instruction"), "X", "{path}");
        assert_eq!(next.text().unwrap(), file.text().unwrap(), "{order}");
        let removed = next.remove(field).unwrap();
        assert_eq!(removed.to_bytes().unwrap(), TABLE);
    }
}

#[test]
fn start_and_end_objects_share_one_edit_and_replay_beside_tables() {
    let mut file = open_bytes(br"{\rtf1\ansi\pard One\par\pard\par Two}").unwrap();
    let mut table = BatchItem::new("add");
    table.kind = Some("table".into());
    table.parent = Some("/body".into());
    table.props = Some(
        litchi_ops::wire_props! {"rows" => 1, "cols" => 2}
            .into_iter()
            .collect(),
    );
    file = file.apply(table).unwrap().file().clone();
    let name = |n| item("bookmark", &[("name", n)]);
    let result = file
        .batch(
            [
                at(P, true, name("first")),
                at(P, true, item("field", &[("type", "pagenum")])),
                at(P, false, name("Größe")),
                at(P, false, item("picture", &[("src", PNG)])),
                at("/body/p[2]", true, name("empty")),
                at("/body/p[3]", false, name("last")),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    let next = result.file();
    for file in [next, &replay(next)] {
        for (i, name) in ["first", "Größe", "empty", "last"].into_iter().enumerate() {
            let path = format!("/bookmark[{}]", i + 1);
            assert_eq!(property(file, &path, "name"), name);
        }
        assert_eq!(property(file, "/field[1]", "instruction"), "PAGE");
        assert_eq!(property(file, "/body/p[1]/picture[1]", "type"), "png");
        assert_eq!(file.text().unwrap(), next.text().unwrap());
    }
    // The start objects stand before the text, the others after it.
    let bytes = next.to_bytes().unwrap();
    let source = String::from_utf8(bytes.to_vec()).unwrap();
    let place = |s| source.find(s).unwrap();
    assert!(place("PAGE") < place("first") && place("first") < place("One"));
    assert!(place("One") < place(r"Gr\u246?") && place(r"Gr\u246?") < place("shppict"));
    let removed = next.remove("/bookmark[2]").unwrap();
    assert_eq!(removed.query("bookmark").unwrap().count(), 3);
    assert!(!String::from_utf8_lossy(&removed.to_bytes().unwrap()).contains("Gr"));
}

#[test]
fn names_of_bookmarks_stay_unique_within_a_batch() {
    let file = open_bytes(super::SOURCE).unwrap();
    let name = item("bookmark", &[("NAME", "Here")]);
    let error = file.batch([&name, &name], BatchMode::Atomic).unwrap_err();
    assert_eq!(error.code(), Code::DuplicateName);
    assert_eq!(error.item(), Some(1));
    assert_eq!(error.property_wire(), Some("NAME"));
    let error = file
        .apply(item("bookmark", &[("name", "a{b")]))
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn removal_keeps_bookmarks_that_cross_the_field_and_takes_nested_fields() {
    let source = br"{\rtf1\ansi\pard A\b{\field{\*\fldinst IF}{\fldrslt x{\*\bkmkstart keep}{\*\bkmkstart own}{\*\bkmkend own}{\field{\*\fldinst PAGE}{\fldrslt 1}}}}text{\*\bkmkend keep}{\field{\*\fldinst DATE}{\fldrslt d}}\par}";
    let file = open_bytes(source).unwrap();
    let path = (1..=2)
        .map(|i| format!("/field[{i}]"))
        .find(|path| property(&file, path, "instruction") == "IF")
        .unwrap();
    let next = file.remove(&path).unwrap();
    assert_eq!(
        next.to_bytes().unwrap(),
        br"{\rtf1\ansi\pard A\b{\*\bkmkstart keep}text{\*\bkmkend keep}{\field{\*\fldinst DATE}{\fldrslt d}}\par}"
    );
    assert_eq!(property(&next, "/field[1]", "instruction"), "DATE");
    // Without the group, the control word needs a delimiter of its own.
    let file = open_bytes(br"{\rtf1\ansi\pard A\b{\field{\*\fldinst PAGE}{\fldrslt 1}}B\par}");
    let next = file.unwrap().remove("/field[1]").unwrap();
    assert_eq!(next.to_bytes().unwrap(), br"{\rtf1\ansi\pard A\b B\par}");
}

#[test]
fn a_bookmark_over_two_paragraphs_loses_both_ends() {
    let source = br"{\rtf1\ansi\pard A{\*\bkmkstart x}B\par C{\*\bkmkend x}D\par}";
    let file = open_bytes(source).unwrap();
    let next = file.remove("/bookmark[1]").unwrap();
    assert_eq!(
        next.to_bytes().unwrap(),
        br"{\rtf1\ansi\pard AB\par CD\par}"
    );
}

#[test]
fn word_files_take_objects_in_every_kind_of_paragraph() {
    for bytes in [
        include_bytes!("../../../../test-data/microsoft-office/word/word-layout-extensions.rtf")
            .as_slice(),
        include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.rtf"),
    ] {
        let file = open_bytes(bytes).unwrap();
        let count = file.query("/body/p").unwrap().count();
        for p in [1, count / 2, count] {
            let path = format!("/body/p[{p}]");
            for start in [true, false] {
                let adds = [
                    item("bookmark", &[("name", "Here")]),
                    item(
                        "hyperlink",
                        &[("url", "https://example.org"), ("text", "x")],
                    ),
                    item("picture", &[("src", PNG)]),
                ];
                let adds = adds.map(|item| at(&path, start, item));
                let result = file.batch(&adds, BatchMode::Atomic).unwrap();
                let next = result.file();
                assert_eq!(next.text().unwrap(), file.text().unwrap());
                assert_eq!(next.query("/body/p").unwrap().count(), count);
                let undone = result.patch().inverse().apply(next).unwrap();
                assert_eq!(undone.to_bytes().unwrap(), bytes);
            }
        }
    }
}

#[test]
fn pictures_share_one_place() {
    let source = br"{\rtf1\ansi\pard A\par}";
    let picture = |start| at(P, start, item("picture", &[("src", PNG), ("alt", "é")]));
    let file = open_bytes(source).unwrap();
    // The first three in one batch, then one at a time.
    let batch = [picture(true), picture(false), picture(false)];
    let mut file = file
        .batch(&batch, BatchMode::Atomic)
        .unwrap()
        .file()
        .clone();
    for start in [true, false] {
        file = file.apply(picture(start)).unwrap().file().clone();
    }
    // A dump holds one copy of an image and says that the others are missing.
    let dump = file.dump().unwrap();
    assert_eq!(dump.warnings().len(), 1);
    let pictures = dump.items().iter();
    let pictures = pictures.filter(|item| item.kind.as_deref() == Some("picture"));
    assert_eq!(pictures.count(), 1);
    for left in (0..5).rev() {
        assert_eq!(property(&file, "/body/p[1]/picture[1]", "alt"), "é");
        let path = format!("/body/p[1]/picture[{}]", left / 2 + 1);
        file = file.remove(&path).unwrap();
        assert_eq!(file.query("picture").unwrap().count(), left);
    }
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn objects_in_any_order_share_one_edit() {
    let source =
        br"{\rtf1\ansi\pard A{\field{\*\fldinst DATE}{\fldrslt d}}\par\pard\par\pard C\par}";
    let file = open_bytes(source).unwrap();
    let link = |i: usize| [("url", ["#a", "#b", "#c", "#d"][i % 4])];
    let adds: Vec<_> = [
        (3, false),
        (1, false),
        (2, true),
        (3, true),
        (2, false),
        (1, true),
        (2, true),
        (3, false),
        (1, false),
    ]
    .into_iter()
    .enumerate()
    .map(|(i, (p, start))| {
        let path = format!("/body/p[{p}]");
        let item = match i % 3 {
            0 => item("hyperlink", &link(i)),
            1 => item("field", &[("fieldType", "page")]),
            _ => item("picture", &[("src", PNG)]),
        };
        at(&path, start, item)
    })
    .collect();
    let mut single = file.clone();
    let paths: Vec<_> = adds
        .iter()
        .map(|item| {
            let commit = single.apply(item).unwrap();
            single = commit.file().clone();
            commit.value().path.clone()
        })
        .collect();
    let result = file.batch(&adds, BatchMode::Atomic).unwrap();
    assert_eq!(result.diagnostics().commits(), 1);
    let batched = result.value().iter().map(|item| match item {
        ItemResult::Applied(applied) => applied.path.clone(),
        other => panic!("{other:?}"),
    });
    assert_eq!(batched.collect::<Vec<_>>(), paths);
    let kinds = ["field", "hyperlink", "picture"];
    for kind in kinds {
        let list = |file: &File| -> Vec<_> {
            let nodes = file.query(kind).unwrap();
            nodes.map(|node| node.unwrap().path().to_string()).collect()
        };
        assert_eq!(list(result.file()), list(&single), "{kind}");
    }
}

fn link(url: &'static str, index: i32) -> BatchItem<'static> {
    let mut item = at(P, false, item("hyperlink", &[("url", url), ("text", url)]));
    item.index = Some(index);
    item
}

fn urls(file: &File) -> Vec<String> {
    let count = file.query("hyperlink").unwrap().count();
    let path = |i| format!("/body/p[1]/hyperlink[{}]", i + 1);
    (0..count)
        .map(|i| property(file, &path(i), "url"))
        .collect()
}

#[test]
fn an_object_at_the_start_precedes_every_leading_object() {
    let picture = open_bytes(br"{\rtf1\ansi\pard mid\par}").unwrap();
    let picture = picture
        .apply(at(
            P,
            true,
            item("picture", &[("src", PNG), ("alt", "old")]),
        ))
        .unwrap();
    let picture = picture.file().to_bytes().unwrap().to_vec();
    let field = br#"{\rtf1\ansi\pard One\par{\b {\field{\*\fldinst HYPERLINK "http://a"}{\fldrslt Alpha}} mid}\par}"#;
    let mark = br"{\rtf1\ansi\pard {\*\bkmkstart a}{\*\bkmkend a}mid\par}";
    let only = br"{\rtf1\ansi\pard {\field{\*\fldinst PAGE}{\fldrslt 1}}\par}";
    for (source, p, first) in [
        (picture.as_slice(), 1, r"{\uc1{\*\shppict"),
        (field.as_slice(), 2, r"{\field{\*\fldinst HYPERLINK"),
        (mark.as_slice(), 1, r"{\*\bkmkstart a}"),
        (only.as_slice(), 1, r"{\field{\*\fldinst PAGE"),
    ] {
        let file = open_bytes(source).unwrap();
        let parent = format!("/body/p[{p}]");
        for (kind, props, path, key) in [
            ("bookmark", vec![("name", "new")], "/bookmark[1]", "name"),
            (
                "field",
                vec![("instruction", "new")],
                "/field[1]",
                "instruction",
            ),
            ("hyperlink", vec![("url", "new")], "hyperlink[1]", "url"),
            (
                "picture",
                vec![("src", PNG), ("alt", "new")],
                "picture[1]",
                "alt",
            ),
        ] {
            let commit = file.apply(at(&parent, true, item(kind, &props))).unwrap();
            let next = commit.file();
            let path = if path.starts_with('/') {
                path.to_owned()
            } else {
                format!("{parent}/{path}")
            };
            assert_eq!(commit.value().path.as_ref().unwrap().to_string(), path);
            assert_eq!(property(next, &path, key), "new");
            assert_eq!(next.text().unwrap(), file.text().unwrap());
            // The new group stands right before the old one.
            let at = String::from_utf8_lossy(source).find(first).unwrap();
            let bytes = next.to_bytes().unwrap();
            assert_eq!(bytes[..at], source[..at], "{kind} before {first}");
            assert!(bytes.ends_with(&source[at..]), "{kind} before {first}");
            let removed = next.remove(path.as_str()).unwrap();
            assert_eq!(removed.to_bytes().unwrap(), source);
        }
    }
}

#[test]
fn an_index_places_an_object_between_the_links_and_pictures_before_the_text() {
    let source = br#"{\rtf1\ansi\pard {\field{\*\fldinst HYPERLINK "a"}{\fldrslt A}}{\field{\*\fldinst PAGE}{\fldrslt 1}}{\field{\*\fldinst HYPERLINK "b"}{\fldrslt B}} mid{\field{\*\fldinst HYPERLINK "c"}{\fldrslt C}}\par}"#;
    let file = open_bytes(source).unwrap();
    for (index, order) in [
        (0, ["new", "a", "b", "c"]),
        (1, ["a", "new", "b", "c"]),
        (2, ["a", "b", "new", "c"]),
    ] {
        let commit = file.apply(link("new", index)).unwrap();
        let path = commit.value().path.as_ref().unwrap().to_string();
        assert_eq!(path, format!("/body/p[1]/hyperlink[{}]", index + 1));
        assert_eq!(urls(commit.file()), order);
        assert_eq!(commit.file().text().unwrap(), file.text().unwrap());
        // The page number follows the first link.
        let field = commit.file().query("field").unwrap();
        assert_eq!(field.count(), 5);
        let page = if index == 0 { "/field[3]" } else { "/field[2]" };
        let page = if index == 1 { "/field[3]" } else { page };
        assert_eq!(property(commit.file(), page, "instruction"), "PAGE");
    }
    let error = file.apply(link("new", 3)).unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedCapability);
    assert!(error.to_string().contains("before the text"), "{error}");
    // A batch gives what single commands give.
    let adds = [("1", 0), ("2", 0), ("3", 2), ("4", 1), ("5", 0)].map(|(url, i)| link(url, i));
    let batched = file.batch(&adds, BatchMode::Atomic).unwrap();
    let mut single = file;
    for add in &adds {
        single = single.apply(add).unwrap().file().clone();
    }
    assert_eq!(
        batched.file().to_bytes().unwrap(),
        single.to_bytes().unwrap()
    );
    assert_eq!(urls(&single), ["5", "2", "4", "1", "3", "a", "b", "c"]);
}

#[test]
fn a_dump_keeps_the_order_of_objects_at_the_start() {
    let source = br#"{\rtf1\ansi\pard {\field{\*\fldinst HYPERLINK "a"}{\fldrslt A}}{\*\bkmkstart m}{\*\bkmkend m}{\field{\*\fldinst PAGE}{\fldrslt 1}}{\field{\*\fldinst HYPERLINK "b"}{\fldrslt B}}mid{\field{\*\fldinst HYPERLINK "c"}{\fldrslt C}}{\field{\*\fldinst HYPERLINK "d"}{\fldrslt D}}\par}"#;
    let next = replay(&open_bytes(source).unwrap());
    assert_eq!(urls(&next), ["a", "b", "c", "d"]);
    let bytes = next.to_bytes().unwrap();
    let text = String::from_utf8(bytes.to_vec()).unwrap();
    let places = [
        "\"a\"",
        "bkmkstart m",
        "PAGE",
        "\"b\"",
        r"\u109",
        "\"c\"",
        "\"d\"",
    ];
    let places = places.map(|part| {
        text.find(part)
            .unwrap_or_else(|| panic!("{part} in {text}"))
    });
    assert!(places.is_sorted(), "{text}");
}

#[test]
fn a_table_before_the_paragraph_is_no_part_of_it() {
    let source = br"{\rtf1\ansi{\*\bkmkstart a}{\*\bkmkend a}\trowd\cellx3000\pard\intbl {\field{\*\fldinst PAGE}{\fldrslt 1}}A\cell\row\pard Two\par}";
    let file = open_bytes(source).unwrap();
    let commit = file.apply(at(P, true, item("bookmark", &[("name", "n")])));
    let commit = commit.unwrap();
    assert_eq!(
        commit.value().path.as_ref().unwrap().to_string(),
        "/bookmark[2]"
    );
    let bytes = commit.file().to_bytes().unwrap();
    let text = String::from_utf8(bytes.to_vec()).unwrap();
    assert!(
        text.ends_with(r"\pard {\*\bkmkstart n}{\*\bkmkend n}Two\par}"),
        "{text}"
    );
}

#[test]
fn fields_of_text_boxes_and_objects_do_not_count() {
    let source = br"{\rtf1\ansi\pard {\shp{\*\shpinst\shpleft0\shptop0\shpright900\shpbottom900{\sp{\sn shapeType}{\sv 202}}{\shptxt \pard box {\field{\*\fldinst PAGE}{\fldrslt 1}}\par}}}{\object\objemb{\*\objdata 00}{\result {\field{\*\fldinst PAGE}{\fldrslt 1}}}}Two\par}";
    let file = open_bytes(source).unwrap();
    for start in [true, false] {
        let commit = file.apply(at(P, start, item("field", &[("type", "date")])));
        let commit = commit.unwrap();
        let path = commit.value().path.as_ref().unwrap().to_string();
        assert_eq!(path, "/field[1]");
        let removed = commit.file().remove("/field[1]").unwrap();
        assert_eq!(removed.to_bytes().unwrap(), source);
    }
}

#[test]
fn staged_notes_comments_and_breaks_count_each_axis_in_command_order() {
    let file = open_bytes(br"{\rtf1\ansi\pard One\par Two\par Three\par}").unwrap();
    let adds = [
        (1, false, "comment"),
        (1, false, "footnote"),
        (1, false, "endnote"),
        (1, false, "pagebreak"),
        (1, true, "pagebreak"),
        (2, false, "pagebreak"),
        (3, true, "comment"),
        (2, true, "comment"),
        (3, true, "comment"),
        (1, false, "comment"),
        (3, false, "comment"),
        (2, false, "footnote"),
        (1, true, "footnote"),
        (2, false, "footnote"),
        (2, false, "pagebreak"),
    ]
    .map(|(p, start, kind)| {
        let props = if kind == "pagebreak" {
            ("breakType", "column")
        } else {
            ("text", "Test")
        };
        at(&format!("/body/p[{p}]"), start, item(kind, &[props]))
    });
    let batch = file.batch(&adds, BatchMode::Atomic).unwrap();
    assert_eq!(batch.diagnostics().commits(), 1);
    let mut single = file;
    for (command, result) in adds.iter().zip(batch.value()) {
        let next = single.apply(command).unwrap();
        let ItemResult::Applied(applied) = result else {
            panic!("{result:?}")
        };
        assert_eq!(applied.path, next.value().path);
        single = next.file().clone();
    }
    for query in ["footnote", "endnote", "comment", "break"] {
        assert_eq!(
            batch.file().query(query).unwrap().count(),
            single.query(query).unwrap().count()
        );
    }
}

#[test]
fn link_visibility_is_local_at_hidden_paragraph_boundaries() {
    for (body, start, hidden) in [
        (r"{\v hid}", true, true),
        (r"{\v hid}", false, false),
        (r"\v hid", false, true),
        (r"\v\v hid", true, true),
        (r"\v {\plain seen}hid", true, false),
        (r"\v {\v0 seen}hid", true, false),
        (r"\v {\v0 seen}hid", false, true),
        (r"\v hid\plain", false, false),
        (r"\v hid\v0", false, false),
    ] {
        let source = format!(r"{{\rtf1\ansi\pard {body}\par}}");
        let file = open_bytes(source.as_bytes()).unwrap();
        for add in [
            item("hyperlink", &[("url", "u"), ("text", "Lk")]),
            item(
                "hyperlink",
                &[("anchor", "Here"), ("text", "Lk"), ("bold", "true")],
            ),
            item(
                "field",
                &[("instruction", r#"hYpErLiNk "u""#), ("text", "Lk")],
            ),
        ] {
            let commit = file.apply(at(P, start, add)).unwrap();
            let next = commit.file();
            let bytes = next.to_bytes().unwrap();
            let raw = std::str::from_utf8(&bytes).unwrap();
            assert_eq!(raw.contains(r"\fldrslt \v0 "), hidden, "{raw}");
            assert_eq!(
                next.get(LINK).unwrap().view().text().unwrap().unwrap(),
                "Lk"
            );
            assert_eq!(
                next.remove(LINK).unwrap().to_bytes().unwrap(),
                source.as_bytes()
            );
            assert_eq!(
                commit
                    .patch()
                    .inverse()
                    .apply(next)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                source.as_bytes()
            );
        }
    }
}

#[test]
fn link_before_a_hidden_run_replays_in_both_modes() {
    let file = open_bytes(
        br#"{\rtf1\ansi\pard {\field{\*\fldinst HYPERLINK "u"}{\fldrslt Lk}}{\v hid}\par}"#,
    )
    .unwrap();
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let blank = litchi_ops::create(FileFormat::Rtf).unwrap();
        let replay = blank.batch(dump.items(), mode).unwrap();
        let next = replay.file();
        assert_eq!(property(next, LINK, "url"), "u");
        assert_eq!(
            next.get(LINK).unwrap().view().text().unwrap().unwrap(),
            "Lk"
        );
        assert_eq!(property(next, "/body/p[1]/r[1]", "vanish"), "true");
    }
}

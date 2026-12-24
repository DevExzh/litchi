//! Where objects go: around text, beside tables and in Word's nested groups.

use super::{P, PNG, item, property};
use litchi_core::FileFormat;

use litchi_ops::{BatchItem, BatchMode, Code, File, ItemResult, open_bytes};

/// Two fields in cells, a cell of two paragraphs and the mark that closes
/// the table, none of which is a paragraph of the body.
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
        (2, false, "/field[4]", "PAGE,DATE,TIME,X"),
        (3, true, "/field[4]", "PAGE,DATE,TIME,X"),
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
    assert!(place("first") < place("PAGE") && place("PAGE") < place("One"));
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

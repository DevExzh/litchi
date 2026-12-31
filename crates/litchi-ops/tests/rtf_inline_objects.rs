//! Main-story object lifecycle, replay and warning retries.
#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, open_bytes, wire_props,
};

#[path = "rtf_inline_objects/bookmarks.rs"]
mod bookmarks;
#[path = "rtf_inline_objects/deleted_fields.rs"]
mod deleted_fields;
#[path = "rtf_inline_objects/fields.rs"]
mod fields;
#[path = "rtf_inline_objects/links.rs"]
mod links;
#[path = "rtf_inline_objects/places.rs"]
mod places;

const SOURCE: &[u8] = br"{\rtf1\ansi\uc0\pard A{\*\extra untouched}\par {\b B}\par}";
const P: &str = "/body/p[1]";
const PIC: &str = "/body/p[1]/picture[1]";
const LINK: &str = "/body/p[1]/hyperlink[1]";
const PNG: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/equations/x-squared.png"
);
const JPEG: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../../test-data/iwork/directory/pages/basic.pages/preview-micro.jpg"
);

fn property(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap_or_else(|| panic!("{key} on {path}"))
        .to_string()
}

fn item(kind: &'static str, props: &[(&'static str, &'static str)]) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.kind = Some(kind.into());
    item.parent = Some(P.into());
    item.props = Some(props.iter().map(|&(k, v)| (Key::wire(k), v)).collect());
    item
}

#[test]
fn picture_lifecycle_preserves_surrounding_source_and_undo() {
    for (src, ty) in [(PNG, "png"), (JPEG, "jpeg")] {
        let before = open_bytes(SOURCE).unwrap();
        let alt = r"Icon {δ}\";
        let commit = before
            .apply(item(
                "picture",
                &[
                    ("src", src),
                    ("alt", alt),
                    ("width", "2in"),
                    ("height", "1in"),
                    ("crop", "10,0,5,0"),
                ],
            ))
            .unwrap();
        let after = commit.file();
        assert_eq!(commit.value().path.as_ref().unwrap().to_string(), PIC);
        assert_eq!(property(after, PIC, "type"), ty);
        assert_eq!(property(after, PIC, "alt"), alt);
        assert_eq!(property(after, PIC, "width"), "5.08cm");
        let data = after.to_bytes().unwrap();
        assert_eq!(after.text().unwrap(), before.text().unwrap());
        assert_eq!(
            after
                .set(PIC, wire_props! {"alt"=>alt,"w"=>"2in"})
                .unwrap()
                .to_bytes()
                .unwrap(),
            data
        );
        let changed = after
            .set(PIC, wire_props! {"alt"=>"other","h"=>"2in"})
            .unwrap();
        assert_eq!(property(&changed, PIC, "height"), "5.08cm");
        assert_eq!(property(&changed, PIC, "alt"), "other");
        assert_eq!(changed.remove(PIC).unwrap().to_bytes().unwrap(), SOURCE);
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(after)
                .unwrap()
                .to_bytes()
                .unwrap(),
            SOURCE
        );
    }
}

#[test]
fn links_fields_and_bookmarks_have_independent_addresses() {
    let file = open_bytes(SOURCE).unwrap();
    let add = file
        .batch(
            [
                item(
                    "hyperlink",
                    &[
                        ("url", "https://example.org/a"),
                        ("text", "Go {δ}"),
                        ("tooltip", r#"a "tip""#),
                    ],
                ),
                item(
                    "field",
                    &[("instruction", r#"CUSTOM "x" \s"#), ("text", "stored")],
                ),
                item("hyperlink", &[("anchor", "Here"), ("text", "local")]),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    let next = add.file();
    assert_eq!(property(next, LINK, "tooltip"), r#"a "tip""#);
    assert_eq!(
        next.get(LINK).unwrap().view().text().unwrap().unwrap(),
        "Go {δ}"
    );
    assert_eq!(
        property(next, "/field[2]", "instruction"),
        r#"CUSTOM "x" \s"#
    );
    assert_eq!(property(next, "/body/p[1]/hyperlink[2]", "anchor"), "Here");
    let next = next
        .remove(LINK)
        .unwrap()
        .remove("/field[1]")
        .unwrap()
        .remove(LINK)
        .unwrap();
    assert_eq!(next.to_bytes().unwrap(), SOURCE);
    let source = open_bytes(br"{\rtf1\ansi\pard X\par}").unwrap();
    let bookmark = source
        .add(P, NewNode::wire("bookmark").prop(Key::wire("name"), "Here"))
        .unwrap();
    assert_eq!(property(&bookmark.file, "/bookmark[1]", "name"), "Here");
    let dump = bookmark.file.dump().unwrap();
    let replay = litchi_ops::create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(property(replay.file(), "/bookmark[1]", "name"), "Here");
    assert_eq!(
        bookmark
            .file
            .remove(&bookmark.path)
            .unwrap()
            .to_bytes()
            .unwrap(),
        source.to_bytes().unwrap()
    );
}

#[test]
fn large_batch_and_dump_replay_share_source_walks() {
    let file = open_bytes(br"{\rtf1\ansi\pard X\par}").unwrap();
    let items = (0..2000).map(|i| {
        if i % 2 == 0 {
            item("field", &[("fieldType", "PAGE"), ("text", "1")])
        } else {
            item(
                "hyperlink",
                &[("url", "https://example.org"), ("text", "site")],
            )
        }
    });
    let added = file.batch(items, BatchMode::Atomic).unwrap();
    assert_eq!(added.diagnostics().commits(), 1);
    let next = added
        .file()
        .apply(item("picture", &[("src", PNG), ("alt", "x")]))
        .unwrap();
    let dump = next.file().dump().unwrap();
    let replay = litchi_ops::create(FileFormat::Rtf)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().query("field").unwrap().count(), 2000);
    assert_eq!(replay.file().query("hyperlink").unwrap().count(), 1000);
    assert_eq!(property(replay.file(), PIC, "alt"), "x");
}

#[test]
fn warn_names_only_unsupported_assignments() {
    let file = open_bytes(SOURCE).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (kind, keep, skip) in [
        ("picture", ("src", PNG), ("ALtText", " trailing ")),
        ("picture", ("src", JPEG), ("cROp", "60")),
        ("field", ("fieldType", "PAGE"), ("IdentiFier", "x")),
        ("field", ("instruction", "PAGE"), ("FldLock", "true")),
        (
            "hyperlink",
            ("anchor", "Here"),
            ("uRl", "https://example.org"),
        ),
        ("hyperlink", ("anchor", "Here"), ("ToolTip", "a\nb")),
        (
            "hyperlink",
            ("url", "https://example.org"),
            ("tEXt", "a\nb"),
        ),
        ("bookmark", ("name", "Here"), ("Other", "x")),
        ("bookmark", ("name", "Here"), ("iD", "2")),
        ("bookmark", ("name", "Here"), ("TeXt", "one\ntwo")),
    ] {
        let cmd = item(kind, &[keep, skip]);
        assert_eq!(
            file.apply(&cmd).unwrap_err().code(),
            Code::UnsupportedProperty
        );
        let expected = file
            .apply(item(kind, &[keep]))
            .unwrap()
            .file()
            .to_bytes()
            .unwrap();
        let once = file.apply_with(&cmd, &warn).unwrap();
        assert_eq!(once.value().warnings[0].property_wire(), Some(skip.0));
        assert_eq!(once.file().to_bytes().unwrap(), expected);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch_with([&cmd], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(ok) = &result.value()[0] else {
                panic!("{kind}")
            };
            assert_eq!(ok.warnings[0].property_wire(), Some(skip.0));
            assert_eq!(result.file().to_bytes().unwrap(), expected);
        }
    }
    let bad = item("picture", &[("src", PNG), ("width", "-1cm")]);
    assert_eq!(
        file.apply_with(&bad, &warn).unwrap_err().code(),
        Code::InvalidValue
    );
}

#[test]
fn pictures_of_other_formats_are_named() {
    let file = open_bytes(SOURCE).unwrap();
    for (src, name) in [
        ("data:image/gif;base64,R0lGODlhAQABAAAAADs=", "GIF"),
        ("data:image/bmp;base64,Qk0AAAAAAAA=", "BMP"),
    ] {
        let error = file.apply(item("picture", &[("Src", src)])).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("Src"));
        assert!(error.to_string().contains(name), "{error}");
        // Without the skipped source there is no picture to add.
        let warn = Options::new().unsupported(Unsupported::Warn);
        let error = file.apply_with(item("picture", &[("Src", src)]), &warn);
        assert_eq!(error.unwrap_err().code(), Code::MissingProperty);
    }
    let broken = item("picture", &[("src", "data:image/png;base64,iVBORw0KGgo=")]);
    assert_eq!(file.apply(broken).unwrap_err().code(), Code::InvalidValue);
}

#[test]
fn word_picture_removal_takes_the_compatibility_copy_only() {
    let bytes = include_bytes!("../../../test-data/microsoft-office/word/word-visual-objects.rtf");
    let file = open_bytes(bytes.as_slice()).unwrap();
    let target = "/body/p[3]/picture[1]";
    let removed = file.remove(target).unwrap();
    let original = litchi_rtf::Package::from_bytes(bytes).unwrap();
    let data = removed.to_bytes().unwrap();
    let next = litchi_rtf::Package::from_bytes(&data).unwrap();
    assert_eq!(original.pictures().len(), next.pictures().len() + 2);
    assert_eq!(original.text(), next.text());
    assert_eq!(&original.pictures()[2..], next.pictures());
}

#[test]
fn add_and_equal_set_keep_the_add_and_repeated_changes_use_staged_values() {
    let source = open_bytes(SOURCE).unwrap();
    let add = item("picture", &[("src", PNG), ("width", "2in"), ("alt", "A")]);
    let mut same = BatchItem::new("set");
    same.path = Some(PIC.into());
    same.props = Some(
        [(Key::wire("width"), "2in"), (Key::wire("alt"), "A")]
            .into_iter()
            .collect(),
    );
    let mut other = same.clone();
    other.props = Some(
        [(Key::wire("alt"), "B"), (Key::wire("width"), "1in")]
            .into_iter()
            .collect(),
    );
    let result = source
        .batch([&add, &same, &other, &same], BatchMode::Atomic)
        .unwrap();
    assert!(matches!(&result.value()[0],ItemResult::Applied(a) if a.changed));
    assert!(matches!(&result.value()[1],ItemResult::Applied(a) if !a.changed));
    assert_eq!(property(result.file(), PIC, "alt"), "A");
    assert_eq!(property(result.file(), PIC, "width"), "5.08cm");
    assert_eq!(
        result
            .patch()
            .inverse()
            .apply(result.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        SOURCE
    );
}

#[test]
fn a_refused_story_rewrite_names_the_text_key_and_keeps_the_author_edit() {
    let source = br"{\rtf1\ansi{\header H{\deleted Earlier}I}Body{\*\atnid A}{\*\atnauthor Ada}\chatn{\*\annotation A\qc B}}";
    let file = open_bytes(source).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for props in [
        wire_props! {"TeXt"=>"Changed","author"=>"Mia"},
        wire_props! {"author"=>"Mia","TeXt"=>"Changed"},
    ] {
        let mut item = BatchItem::new("set");
        item.path = Some("/comments/comment[1]".into());
        item.props = Some(props.into_iter().collect());
        let once = file.apply_with(&item, &warn).unwrap();
        assert_eq!(once.value().warnings[0].property_wire(), Some("TeXt"));
        let expected = std::str::from_utf8(source).unwrap().replace("Ada", "Mia");
        assert_eq!(once.file().to_bytes().unwrap(), expected.as_bytes());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch_with([&item], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(ok) = &batch.value()[0] else {
                panic!("author edit failed")
            };
            assert_eq!(ok.warnings[0].property_wire(), Some("TeXt"));
            assert_eq!(batch.file().to_bytes().unwrap(), expected.as_bytes());
        }
    }
}

#[test]
fn a_queued_note_edit_leaves_header_history_in_place() {
    let source = br"{\rtf1\ansi{\header H{\deleted Earlier}I}Body{\footnote A\qc B}}";
    let file = open_bytes(source).unwrap();
    let mut item = BatchItem::new("set");
    item.path = Some("/footnote[1]".into());
    item.props = Some(wire_props! {"tExT"=>"Changed"}.into_iter().collect());
    let after = file.apply(&item).unwrap();
    let bytes = after.file().to_bytes().unwrap();
    assert!(String::from_utf8_lossy(&bytes).contains(r"{\header H{\deleted Earlier}I}"));
    assert_eq!(
        after
            .patch()
            .inverse()
            .apply(after.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        source
    );
    assert_eq!(file.to_bytes().unwrap(), source);
}

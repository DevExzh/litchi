//! Main-story object lifecycle, replay and warning retries.
#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{
    BatchItem, BatchMode, Code, File, ItemResult, Key, NewNode, open_bytes, wire_props,
};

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
        .unwrap()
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
    assert_eq!(property(next, LINK, "text"), "Go {δ}");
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
        ("field", ("instruction", "PAGE"), ("FieldType", "DATE")),
        (
            "hyperlink",
            ("anchor", "Here"),
            ("uRl", "https://example.org"),
        ),
        ("hyperlink", ("anchor", "Here"), ("ToolTip", "a\nb")),
        ("bookmark", ("name", "Here"), ("Other", "x")),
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

use super::{FileFormat, open_bytes, prop, regressions::document, text};
use litchi_ops::{BatchMode, Key, props};

const NUMBERS: &str = r#"<text:list-style style:name="N"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style>"#;

#[test]
fn native_items_without_restarts_keep_live_numbers() {
    for (outer, start, end, close) in [
        (
            r#"<text:list text:style-name="N">"#,
            "<text:list-item>",
            "</text:list-item>",
            "</text:list>",
        ),
        (
            "",
            r#"<text:numbered-paragraph text:style-name="N" text:list-id="L">"#,
            "</text:numbered-paragraph>",
            "",
        ),
    ] {
        let mut body = outer.to_owned();
        for t in ["one", "two", "three"] {
            body.push_str(&format!("{start}<text:p>{t}</text:p>{end}"));
        }
        body.push_str(close);
        let source = document(NUMBERS, &body);
        let dump = source.dump().unwrap();
        let blank = litchi_ops::create(FileFormat::Odt).unwrap();
        let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
        for (i, t) in [(1, "one"), (2, "two"), (3, "three")] {
            let path = format!("/body/p[{i}]");
            assert_eq!(text(replay.file(), &path), t);
            assert_eq!(
                prop(replay.file(), &path, "listStyle").as_deref(),
                Some("ordered")
            );
            assert_eq!(prop(replay.file(), &path, "start"), None);
        }
    }
}

#[test]
fn renumbering_only_writes_requested_starts() {
    let source = document(
        "",
        "<text:p>one</text:p><text:p>two</text:p><text:p>three</text:p>",
    );
    let ordered = source
        .set(
            litchi_ops::QueryArg::parse("/body/p").unwrap(),
            props! {Key::wire("listStyle")=>"ordered"},
        )
        .unwrap();
    let changed = ordered
        .set(
            "/body/p[2]",
            props! {Key::wire("numLevel")=>1,Key::wire("listStyle")=>"bullet"},
        )
        .unwrap();
    let xml = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
    assert!(!xml.contains("start-value"));
    assert_eq!(
        xml.matches(r#"text:continue-list="litchiList1""#).count(),
        1
    );
    let removed = changed.remove("/body/p[1]").unwrap();
    assert_eq!(text(&removed, "/body/p[1]"), "two");
    assert_eq!(
        prop(&removed, "/body/p[1]", "numLevel").as_deref(),
        Some("1")
    );
    let restarted = removed
        .set("/body/p[2]", props! {Key::wire("start")=>4})
        .unwrap();
    let bytes = restarted.to_bytes().unwrap();
    assert_eq!(
        String::from_utf8_lossy(&bytes)
            .matches("start-value")
            .count(),
        1
    );
    assert_eq!(
        restarted
            .set("/body/p[2]", props! {Key::wire("start")=>4})
            .unwrap()
            .to_bytes()
            .unwrap(),
        bytes
    );
}

#[test]
fn a_plain_cell_run_and_its_new_layout_share_one_command() {
    let cell = r#"<table:table-cell><text:p text:style-name="P">cell</text:p></table:table-cell>"#;
    let table = format!(
        r#"<table:table table:name="T"><table:table-column/><table:table-row>{cell}</table:table-row></table:table>"#
    );
    let source = document(
        r#"<style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:padding="1.42pt"/></style:style>"#,
        "TABLE",
    );
    let xml = String::from_utf8(source.to_bytes().unwrap())
        .unwrap()
        .replace("TABLE", &table)
        .replace(
            "<office:document ",
            r#"<office:document xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" "#,
        );
    let source = open_bytes(xml.into_bytes()).unwrap();
    let dump = source.dump().unwrap();
    let path = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.path.as_deref() == Some(path) || i.parent.as_deref() == Some(path))
            .count(),
        1
    );
    let blank = litchi_ops::create(FileFormat::Odt).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(text(replay.file(), path), "cell");
    assert_eq!(
        prop(replay.file(), path, "padding.left").as_deref(),
        Some("1.42pt")
    );
}

#[test]
fn adjacent_lists_restart_only_at_the_new_list() {
    let list = r#"<text:list text:style-name="N"><text:list-item><text:p>A</text:p></text:list-item><text:list-item><text:p>B</text:p></text:list-item></text:list>"#;
    let src = document(NUMBERS, &list.repeat(2));
    let dump = src.dump().unwrap();
    let blank = litchi_ops::create(FileFormat::Odt).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    for i in 1..=4 {
        assert_eq!(
            prop(replay.file(), &format!("/body/p[{i}]"), "start").as_deref(),
            (i == 3).then_some("1")
        );
    }
}

#[test]
fn list_level_seed_applies_to_just_the_first_item() {
    let styles = NUMBERS.replace("text:level=", r#"text:start-value="5" text:level="#);
    let src = document(
        &styles,
        r#"<text:list text:style-name="N"><text:list-item><text:p>A</text:p></text:list-item><text:list-item><text:p>B</text:p></text:list-item></text:list>"#,
    );
    let dump = src.dump().unwrap();
    assert_eq!(dump.items().len(), 4);
    assert_eq!(dump.items()[1].kind.as_deref(), Some("abstractNum"));
    let blank = litchi_ops::create(FileFormat::Odt).unwrap();
    let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(
        prop(replay.file(), "/body/p[1]", "start").as_deref(),
        Some("5")
    );
    assert_eq!(prop(replay.file(), "/body/p[2]", "start"), None);
}

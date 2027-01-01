//! Control properties share the same edit and readback on both owners.

use super::{Code, File, NewNode, document_xml, fixture, open, package, property, reopen, text};
use litchi_ops::{
    BatchItem, BatchMode, ItemResult, Props,
    batch::{Options, Unsupported},
};

fn add(file: &File, parent: &str, path: &str, props: &[(&str, &str)]) -> File {
    let added = file
        .add(
            parent,
            NewNode::wire("contentcontrol")
                .with_props(Props::from_wire(props.iter().copied()))
                .unwrap(),
        )
        .unwrap();
    assert_eq!(added.path.to_string(), path);
    added.into_file()
}

#[test]
fn date_and_list_values_survive_reopen_and_undo() {
    let date = [
        ("format", "M/d/yyyy"),
        ("date.fullDate", "2013-04-16T00:00:00Z"),
        ("date.lid", "en-US"),
        ("date.calendar", "gregorian"),
        ("date.storeMappedDataAs", "dateTime"),
        ("placeholder", "true"),
        ("placeholderText", "Name & date"),
        ("text", "4/16/2013"),
    ];
    for eager in [false, true] {
        let path = "/body/sdt[2]";
        let file = add(
            &open(eager, fixture()),
            "/body",
            path,
            &[("type", "date"), ("alias", "When")],
        );
        let before = file.to_bytes().unwrap();
        let edit = file
            .edit(|tx| {
                tx.set(path, Props::from_wire(date))?;
                Ok(())
            })
            .unwrap();
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let file = reopen(edit.file(), eager);
        for (k, v) in &date[..date.len() - 1] {
            assert_eq!(property(&file, path, k).as_deref(), Some(*v), "{k}");
        }
        assert_eq!(text(&file, path), "4/16/2013");
        assert_eq!(
            file.set(path, Props::from_wire(date.into_iter().rev()))
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
        assert_eq!(text(&file, "/body/sdt[1]"), "Control");
        let cell = "/body/tbl[1]/tr[1]/tc[1]";
        let path = "/body/tbl[1]/tr[1]/tc[1]/sdt[1]";
        let file = add(
            &file,
            cell,
            path,
            &[
                ("items", "A&B|X,B"),
                ("dropDown.lastValue", "X"),
                ("type", "dropdown"),
            ],
        );
        assert_eq!(property(&file, path, "items").unwrap(), "A&B|X,B");
        let file = file
            .set(path, Props::from_wire([("items", "One|X,Two|Y")]))
            .unwrap();
        let file = reopen(&file, eager);
        assert_eq!(property(&file, path, "dropDown.lastValue").unwrap(), "X");
        assert_eq!(property(&file, path, "items").unwrap(), "One|X,Two|Y");
        assert_eq!(text(&file, "/body/tbl[1]/tr[1]/tc[2]"), "B1");
    }
}

#[test]
fn checkbox_updates_one_inline_glyph_and_cannot_contradict_text() {
    for eager in [false, true] {
        let path = "/body/p[1]/sdt[1]";
        let file = add(
            &open(eager, fixture()),
            "/body/p[1]",
            path,
            &[("checked", "true"), ("type", "checkbox")],
        );
        let file = reopen(&file, eager);
        assert_eq!(property(&file, path, "checked").unwrap(), "true");
        assert_eq!(text(&file, path), "☒");
        assert_eq!(
            file.query("sdt")
                .unwrap()
                .collect::<Result<Vec<_>, _>>()
                .unwrap()
                .len(),
            2
        );
        let parent = file
            .query("p:has(sdt)")
            .unwrap()
            .collect::<Result<Vec<_>, _>>()
            .unwrap();
        assert_eq!(parent.len(), 1);
        for values in [
            [("checked", "false"), ("text", "☒")],
            [("text", "☒"), ("checked", "false")],
        ] {
            assert!(file.set(path, Props::from_wire(values)).is_err());
        }
        let file = file
            .set(path, Props::from_wire([("checked", "false")]))
            .unwrap();
        assert_eq!(text(&file, path), "☐");
        assert_eq!(text(&file, "/body/p[1]/r[1]"), "Lead ");
        assert_eq!(
            file.set(path, Props::from_wire([("checked", "false")]))
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn edits_keep_other_prefixes_and_extensions() {
    for ns in [
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "http://purl.oclc.org/ooxml/wordprocessingml/main",
    ] {
        let xml = format!(
            r#"<a:document xmlns:a="{ns}" xmlns:z="urn:unknown"><a:body><a:sdt><a:sdtPr><a:comboBox z:keep="1"><a:listItem a:value="A"/><z:extra/></a:comboBox></a:sdtPr><a:sdtContent><a:p><a:r><a:rPr><a:b/></a:rPr><a:t z:attr="v">A</a:t></a:r></a:p></a:sdtContent></a:sdt><a:sectPr/></a:body></a:document>"#
        );
        let path = "/body/sdt[1]";
        let file = open(false, package(&xml));
        let file = file
            .set(
                path,
                Props::from_wire([
                    ("comboBox.lastValue", "B"),
                    ("items", "A,B"),
                    ("text", " B "),
                    ("tag", "a&b"),
                ]),
            )
            .unwrap();
        let xml = document_xml(&file);
        for token in [
            r#"z:keep="1""#,
            "<z:extra/>",
            r#"z:attr="v""#,
            "<a:rPr><a:b/></a:rPr>",
        ] {
            assert!(xml.contains(token), "{xml}");
        }
        assert_eq!(text(&file, path), " B ");
        assert_eq!(property(&file, path, "comboBox.lastValue").unwrap(), "B");
    }
}

#[test]
fn warning_retries_use_the_original_lock_and_spelling() {
    let path = "/body/sdt[1]";
    let initial = open(false, fixture());
    let locked = initial
        .set(path, Props::from_wire([("lock", "contentLocked")]))
        .unwrap();
    for (file, bad, good) in [
        (&locked, ("TeXt", "x"), ("lock", "unlocked")),
        (&initial, ("ChEcKeD", "true"), ("tag", "new")),
    ] {
        for keys in [[bad, good], [good, bad]] {
            let mut item = BatchItem::new("set");
            item.path = Some(path.into());
            item.props = Some(Props::from_wire(keys));
            assert_eq!(
                file.apply(&item).unwrap_err().code(),
                Code::UnsupportedProperty
            );
            let options = Options::new().unsupported(Unsupported::Warn);
            let single = file.apply_with(&item, &options).unwrap();
            assert_eq!(single.value().warnings[0].property_wire(), Some(bad.0));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file
                    .batch_with([item.clone()], &options.mode(mode))
                    .unwrap();
                let ItemResult::Applied(ok) = &batch.value()[0] else {
                    panic!("expected a partial edit")
                };
                assert_eq!(ok.warnings[0].property_wire(), Some(bad.0));
                assert_eq!(property(batch.file(), path, good.0).unwrap(), good.1);
                assert_eq!(text(batch.file(), path), "Control");
            }
        }
    }
    for keys in [
        [("tag", "a"), ("TAG", "a")],
        [("lock", "nonsense"), ("alias", "a")],
    ] {
        assert_eq!(
            initial
                .set(path, Props::from_wire(keys))
                .unwrap_err()
                .code(),
            Code::InvalidValue
        );
    }
}

#[test]
fn checking_repairs_stale_symbols_and_keeps_equal_targets_byte_exact() {
    let control = |glyph: &str| {
        format!(
            r#"<w:sdt><w:sdtPr><w:alias w:val="Check"/><c:checkbox><c:checked c:val="true"/><c:checkedState c:val="2713"/></c:checkbox></w:sdtPr><w:sdtContent><w:p><w:r><w:t>{glyph}</w:t></w:r></w:p></w:sdtContent></w:sdt>"#
        )
    };
    let correct = control("✓");
    let source = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:c="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{correct}{}</w:body></w:document>"#,
        control("☐")
    );
    let file = open(false, package(&source));
    let path = "/body/sdt[alias='Check']";
    let same = Props::from_wire([("checked", "true")]);
    let fixed = file.set(path, same.clone()).unwrap();
    assert_eq!(document_xml(&fixed).matches(&correct).count(), 2);
    assert_eq!(
        fixed.set(path, same).unwrap().to_bytes().unwrap(),
        fixed.to_bytes().unwrap()
    );
}

#[test]
fn a_noop_set_does_not_swallow_the_added_control() {
    let file = open(false, fixture());
    let items=litchi_ops::batch::from_bytes(br#"[
        {"command":"add","parent":"/body","type":"sdt","props":{"type":"text","alias":"Label","text":"value"}},
        {"command":"set","path":"/body/sdt[2]","props":{"text":"value","alias":"Label"}}
    ]"#,&Default::default()).unwrap();
    let edit = file.batch(items, BatchMode::Atomic).unwrap();
    assert!(matches!(&edit.value()[0],ItemResult::Applied(add) if add.changed));
    assert!(matches!(&edit.value()[1],ItemResult::Applied(set) if !set.changed));
    assert_eq!(text(&reopen(edit.file(), false), "/body/sdt[2]"), "value");
    assert_eq!(
        edit.patch()
            .inverse()
            .apply(edit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
}

#[test]
fn picture_control_cannot_display_plain_text() {
    let file = open(false, fixture());
    let mut item = BatchItem::new("add");
    item.parent = Some("/body".into());
    item.kind = Some("sdt".into());
    item.props = Some(Props::from_wire([
        ("type", "picture"),
        ("TeXt", "label"),
        ("tag", "photo"),
    ]));
    let edit = file
        .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
        .unwrap();
    assert_eq!(edit.value().warnings[0].property_wire(), Some("TeXt"));
    assert_eq!(
        property(edit.file(), "/body/sdt[2]", "tag").unwrap(),
        "photo"
    );
    assert_eq!(text(edit.file(), "/body/sdt[2]"), "");
}

#[path = "controls/display.rs"]
mod display;

#[path = "controls/selection.rs"]
mod selection;

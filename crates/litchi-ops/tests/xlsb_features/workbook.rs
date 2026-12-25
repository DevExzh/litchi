//! Workbook flags and the theme.

use super::{prop, props, reopen, workbook};
use litchi_core::FileFormat;
use litchi_ops::{BatchMode, Code, File, Key, NewNode, create, open_bytes};

fn excel() -> File {
    open_bytes(
        include_bytes!(
            "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb"
        )
        .to_vec(),
    )
    .unwrap()
}

#[test]
fn flags_round_trip_and_replay() {
    let flags = [
        ("workbook.lockStructure", "true"),
        ("workbook.lockWindows", "true"),
        ("workbook.filterPrivacy", "true"),
        ("workbook.showObjects", "placeholders"),
    ];
    for file in [workbook(), excel()] {
        let source = file.to_bytes().unwrap();
        for (key, value) in flags {
            assert_eq!(prop(&file, "/", key), None, "{key}");
            let edit = file
                .edit(|tx| tx.set("/", props! {Key::wire(key) => value}))
                .unwrap();
            for eager in [true, false] {
                let changed = reopen(edit.file(), eager);
                for (other, _) in flags {
                    let expected = (other == key).then_some(value);
                    assert_eq!(prop(&changed, "/", other).as_deref(), expected, "{other}");
                }
                let same = changed.set("/", props! {Key::wire(key) => value}).unwrap();
                assert_eq!(same.to_bytes().unwrap(), changed.to_bytes().unwrap());
            }
            let undone = edit.patch().inverse().apply(edit.file()).unwrap();
            assert_eq!(undone.to_bytes().unwrap(), source, "{key}");
        }
    }
    let file = flags.iter().fold(workbook(), |file, (key, value)| {
        file.set("/", props! {Key::wire(*key) => *value}).unwrap()
    });
    let dump = file.dump().unwrap();
    let replayed = create(FileFormat::Xlsb)
        .unwrap()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    for (key, value) in flags {
        assert_eq!(
            prop(replayed.file(), "/", key).as_deref(),
            Some(value),
            "{key}"
        );
    }
    let off = file
        .set(
            "/",
            props! {
                Key::wire("lockStructure") => false,
                Key::wire("lockWindows") => false,
                Key::wire("showObjects") => "all"
            },
        )
        .unwrap();
    assert_eq!(prop(&off, "/", "workbook.lockStructure"), None);
    assert_eq!(prop(&off, "/", "workbook.showObjects"), None);
    assert_eq!(
        prop(&off, "/", "workbook.filterPrivacy").as_deref(),
        Some("true")
    );
}

#[test]
fn theme_colors_and_fonts_change_in_the_theme_part() {
    let file = excel();
    let source = file.to_bytes().unwrap();
    for (key, new) in [
        ("theme.color.accent1", "#123456"),
        ("theme.color.dk1", "#101010"),
        ("theme.font.minor.latin", "Carlito"),
    ] {
        let old = prop(&file, "/", key).unwrap();
        let same = file
            .set("/", props! {Key::wire(key) => old.as_str()})
            .unwrap();
        assert_eq!(same.to_bytes().unwrap(), source, "{key}");
        let edit = file
            .edit(|tx| tx.set("/", props! {Key::wire(key) => new}))
            .unwrap();
        for eager in [true, false] {
            let changed = reopen(edit.file(), eager);
            assert_eq!(prop(&changed, "/", key).as_deref(), Some(new));
            assert_eq!(
                prop(&changed, "/", "theme.color.accent2"),
                prop(&file, "/", "theme.color.accent2")
            );
        }
        let undone = edit.patch().inverse().apply(edit.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), source, "{key}");
        let back = edit
            .file()
            .set("/", props! {Key::wire(key) => old.as_str()})
            .unwrap();
        assert_eq!(prop(&back, "/", key), Some(old));
    }
    // A new workbook has the default theme, so a dump assigns the rest.
    assert!(
        workbook()
            .dump()
            .unwrap()
            .items()
            .iter()
            .all(|item| { !serde_json::to_string(item).unwrap().contains("theme.") })
    );
    let changed = workbook()
        .set(
            "/",
            props! {
                Key::wire("theme.color.lt2") => "#ABCDEF",
                Key::wire("theme.font.major.latin") => "Carlito"
            },
        )
        .unwrap();
    let replayed = create(FileFormat::Xlsb)
        .unwrap()
        .batch(changed.dump().unwrap().items(), BatchMode::Atomic)
        .unwrap();
    for (key, value) in [
        ("theme.color.lt2", "#ABCDEF"),
        ("theme.font.major.latin", "Carlito"),
    ] {
        assert_eq!(prop(replayed.file(), "/", key).as_deref(), Some(value));
    }
}

#[test]
fn a_property_without_a_place_is_refused_by_name() {
    let error = excel()
        .set(
            "/",
            props! {Key::wire("workbook.dateCompatibility") => true},
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("workbook.dateCompatibility"));
    // A workbook without a theme part.
    let bare = open_bytes(include_bytes!("../../../../test-data/ooxml/xlsb/Simple.xlsb").to_vec())
        .unwrap();
    let error = bare
        .set("/", props! {Key::wire("Theme.color.accent1") => "#010203"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("Theme.color.accent1"));
}

#[test]
fn settings_and_document_properties_share_a_command() {
    use litchi_ops::Props;
    use litchi_ops::batch::{BatchItem, Options, Unsupported};
    let file = workbook();
    let source = file.to_bytes().unwrap();
    let lock = ("workbook.lockStructure", "true");
    for pairs in [[lock, ("title", "Plan")], [("title", "Plan"), lock]] {
        let edit = file
            .edit(|tx| tx.set("/", Props::from_wire(pairs)))
            .unwrap();
        let read = reopen(edit.file(), false);
        assert_eq!(prop(&read, "/", "title").as_deref(), Some("Plan"));
        assert_eq!(prop(&read, "/", lock.0).as_deref(), Some("true"));
        let undone = edit.patch().inverse().apply(edit.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), source);
    }
    // A key without a place in XLSB is the one that is named and skipped.
    let absent = ("workbook.DateCompatibility", "true");
    for pairs in [[lock, absent], [absent, lock]] {
        let mut item = BatchItem::new("set");
        item.path = Some("/".into());
        item.props = Some(Props::from_wire(pairs));
        assert_eq!(
            file.apply(&item).unwrap_err().property_wire(),
            Some(absent.0)
        );
        let options = Options::new().unsupported(Unsupported::Warn);
        let done = file.apply_with(&item, &options).unwrap();
        assert_eq!(done.value().warnings.len(), 1);
        assert_eq!(done.value().warnings[0].property_wire(), Some(absent.0));
        assert_eq!(prop(done.file(), "/", lock.0).as_deref(), Some("true"));
    }
}

/// A locked structure takes no more sheets, so a dump locks last.
#[test]
fn a_locked_workbook_with_two_sheets_replays() {
    for key in ["workbook.lockStructure", "workbook.lockWindows"] {
        let file = workbook()
            .edit(|tx| {
                tx.add("/", NewNode::wire("sheet").prop(Key::wire("name"), "Two"))?;
                tx.set("/Sheet1/A1", props! {Key::wire("value") => "x"})?;
                tx.set("/", props! {Key::wire(key) => true})
            })
            .unwrap();
        let replayed = create(FileFormat::Xlsb)
            .unwrap()
            .batch(file.file().dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
        assert_eq!(prop(replayed.file(), "/", key).as_deref(), Some("true"));
        assert_eq!(replayed.file().query("sheet").unwrap().count(), 2);
    }
}

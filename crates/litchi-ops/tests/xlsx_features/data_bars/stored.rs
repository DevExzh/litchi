//! Bars other producers store: damaged neighbors, kept axis colors,
//! unordered priorities, and dumps of many sheets.
use super::super::{NewNode, prop, props, workbook};
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{BatchMode, Code, EditOptions, File, Key};
use std::io::{Cursor, Read, Write};

const FIRST: &str = "/sheet[1]/cf[1]";
const THIRD: &str = "/sheet[1]/cf[3]";

/// Three linked bars, with the worksheet markup changed by `change`.
fn stored(change: impl Fn(String) -> String) -> File {
    let file = workbook()
        .edit(|tx| {
            for (range, color) in [
                ("A1:A5", "#110000"),
                ("B1:B5", "#220000"),
                ("C1:C5", "#330000"),
            ] {
                let bar = NewNode::wire("databar")
                    .prop(Key::wire("ref"), range)
                    .prop(Key::wire("negativeColor"), color);
                tx.add("/Sheet1", bar)?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap()
        .into_file();
    let bytes = file.to_bytes().unwrap();
    let mut archive = zip::ZipArchive::new(Cursor::new(&bytes[..])).unwrap();
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().unwrap().into_owned();
        let mut contents = Vec::new();
        entry.read_to_end(&mut contents).unwrap();
        if name == "xl/worksheets/sheet1.xml" {
            let before = String::from_utf8(contents).unwrap();
            let after = change(before.clone());
            assert_ne!(before, after);
            contents = after.into_bytes();
        }
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(&contents).unwrap();
    }
    litchi_ops::open_bytes(zip.finish().unwrap().into_inner()).unwrap()
}

/// The part of the markup from the last `<x14:cfRule` on, changed.
fn last_extension(xml: &str, change: impl Fn(&str) -> String) -> String {
    let at = xml.rfind("<x14:cfRule").unwrap();
    format!("{}{}", &xml[..at], change(&xml[at..]))
}

fn assert_unchanged(file: &File, path: &str, key: &'static str) {
    let value = prop(file, path, key).unwrap();
    let after = file.set(path, props! {Key::wire(key) => value}).unwrap();
    assert_eq!(after.to_bytes().unwrap(), file.to_bytes().unwrap(), "{key}");
}

fn warnings(file: &File) -> usize {
    let dump = file.dump().unwrap();
    let bars = |w: &&litchi_ops::Error| w.message().contains("data bars");
    dump.warnings().iter().filter(bars).count()
}

#[test]
fn a_damaged_bar_refuses_only_its_own_edits() {
    type Change = fn(String) -> String;
    let cases: [(Change, &str); 3] = [
        (
            |xml| xml.replace("<xm:sqref>C1:C5<", "<xm:sqref>C1:C6<"),
            "different ranges",
        ),
        (
            |xml| {
                last_extension(&xml, |s| {
                    s.replace(
                        "<x14:axisColor",
                        r#"<x14:axisColor rgb="FF010101"/><x14:axisColor"#,
                    )
                })
            },
            "more than once",
        ),
        (
            |xml| {
                let ids: Vec<_> = xml
                    .match_indices(r#"dataBar" id="{"#)
                    .map(|(at, found)| xml[at + found.len() - 1..][..38].to_owned())
                    .collect();
                xml.replace(&ids[2], &ids[1])
            },
            "extension id",
        ),
    ];
    for (change, reason) in cases {
        let file = stored(change);
        assert_unchanged(&file, FIRST, "negativeColor");
        let edited = file
            .set(FIRST, props! {Key::wire("axisPosition") => "middle"})
            .unwrap();
        assert_eq!(
            prop(&edited, FIRST, "axisPosition").as_deref(),
            Some("middle")
        );
        let error = file
            .set(THIRD, props! {Key::wire("axisPosition") => "middle"})
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        assert!(error.message().contains(reason), "{error}");
    }
}

#[test]
fn a_second_extension_container_blocks_only_new_extensions() {
    let file = stored(|xml| {
        let at = xml.rfind("<ext ").unwrap();
        let end = xml.rfind("</extLst>").unwrap();
        let list = xml[at..end].find("<x14:conditionalFormatting ").unwrap();
        let close = xml[at..end].rfind("</x14:conditionalFormattings>").unwrap();
        let empty = format!("{}{}", &xml[at..at + list], &xml[at + close..end]);
        format!("{}{empty}{}", &xml[..end], &xml[end..])
    });
    let change = || props! {Key::wire("direction") => "rightToLeft"};
    let edited = file.set(FIRST, change()).unwrap();
    assert_eq!(
        prop(&edited, FIRST, "direction").as_deref(),
        Some("rightToLeft")
    );
    let bar = NewNode::wire("databar").prop(Key::wire("direction"), "context");
    assert!(file.add("/Sheet1", bar).is_err());
}

#[test]
fn a_hidden_axis_keeps_its_stored_color() {
    let file =
        stored(|xml| xml.replacen(r#"axisPosition="automatic""#, r#"axisPosition="none""#, 1));
    assert_eq!(prop(&file, FIRST, "axisColor").as_deref(), Some("#000000"));
    for key in ["negativeColor", "axisColor", "axisPosition", "direction"] {
        assert_unchanged(&file, FIRST, key);
    }
    let both = props! {Key::wire("axisPosition") => "none", Key::wire("axisColor") => "#000000"};
    let same = file.set(FIRST, both).unwrap();
    assert_eq!(same.to_bytes().unwrap(), file.to_bytes().unwrap());

    let edited = file
        .set(
            FIRST,
            props! {Key::wire("direction") => "leftToRight", Key::wire("negativeColor") => "#112233"},
        )
        .unwrap();
    for (key, value) in [
        ("axisPosition", "none"),
        ("axisColor", "#000000"),
        ("direction", "leftToRight"),
        ("negativeColor", "#112233"),
    ] {
        assert_eq!(prop(&edited, FIRST, key).as_deref(), Some(value));
    }
    let color = props! {Key::wire("axisColor") => "#445566"};
    let both = props! {Key::wire("axisColor") => "#445566", Key::wire("axisPosition") => "none"};
    assert!(file.set(FIRST, color).is_err());
    assert!(file.set(FIRST, both).is_err());
    let shown = file
        .set(FIRST, props! {Key::wire("axisPosition") => "middle"})
        .unwrap();
    assert_eq!(prop(&shown, FIRST, "axisColor").as_deref(), Some("#000000"));
}

#[test]
fn showing_an_axis_keeps_a_theme_color() {
    let file = stored(|xml| {
        xml.replacen(r#"axisPosition="automatic""#, r#"axisPosition="none""#, 1)
            .replacen(r#"axisColor rgb="FF000000""#, r#"axisColor theme="4""#, 1)
    });
    let before = prop(&file, FIRST, "axisColor");
    let shown = file
        .set(FIRST, props! {Key::wire("axisPosition") => "automatic"})
        .unwrap();
    assert_eq!(prop(&shown, FIRST, "axisColor"), before);
    assert_eq!(
        prop(&shown, FIRST, "axisPosition").as_deref(),
        Some("automatic")
    );
}

#[test]
fn dump_keeps_the_winning_bar_and_warns_about_what_it_leaves_out() {
    let unordered = stored(|xml| xml.replace(r#"priority="1""#, r#"priority="9""#));
    assert_eq!(warnings(&unordered), 0);
    let dump = unordered.dump().unwrap();
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    let order: Vec<_> = (1..=3)
        .map(|n| prop(replay.file(), &format!("/sheet[1]/cf[{n}]"), "ref").unwrap())
        .collect();
    assert_eq!(order, ["B1:B5", "C1:C5", "A1:A5"]);
    assert_eq!(prop(replay.file(), THIRD, "priority").as_deref(), Some("9"));

    let same = r#"<x14:dataBar negativeBarColorSameAsPositive="1""#;
    let flagged = stored(|xml| last_extension(&xml, |s| s.replace("<x14:dataBar", same)));
    let other_range = stored(|xml| xml.replace("<xm:sqref>C1:C5<", "<xm:sqref>C1:C6<"));
    for file in [&flagged, &other_range] {
        assert_eq!(warnings(file), 1);
        let dump = file.dump().unwrap();
        let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
        // Two classic rules, then their extensions.
        assert_eq!(prop(replay.file(), THIRD, "ref").as_deref(), Some("A1:A5"));
    }
    // The flag would hide a new negative color.
    let edited = flagged
        .set(THIRD, props! {Key::wire("negativeColor") => "#00AA00"})
        .unwrap();
    assert_eq!(warnings(&edited), 0);
}

#[test]
fn a_missing_rule_is_not_found() {
    let file = stored(|xml| xml.replace(r#"priority="1""#, r#"priority="9""#));
    let change = || props! {Key::wire("axisColor") => "#123456"};
    let direct = file.set("/Sheet1/cf[99]", change()).unwrap_err();
    let staged = file
        .edit(|tx| {
            tx.set(FIRST, change())?;
            tx.set("/Sheet1/cf[99]", change())
        })
        .unwrap_err();
    assert_eq!(direct.code(), Code::PathNotFound);
    assert_eq!(staged.code(), Code::PathNotFound);
}

/// A replay with bars needs no more history than one without them, apart
/// from the bytes of the bars.
#[test]
fn bars_of_many_sheets_share_the_history_of_the_values() {
    const SHEETS: usize = 12;
    let text = "lorem ipsum ".repeat(300);
    let source = workbook()
        .edit(|tx| {
            for sheet in 1..=SHEETS {
                if sheet > 1 {
                    let name = format!("S{sheet}");
                    tx.add("/", NewNode::wire("sheet").prop(Key::wire("name"), name))?;
                }
                let parent = format!("/sheet[{sheet}]");
                for row in 1..=8 {
                    let value = props! {Key::wire("value") => format!("{sheet} {row} {text}")};
                    tx.set(&format!("{parent}/A{row}"), value)?;
                }
                let bar = NewNode::wire("databar").prop(Key::wire("negativeColor"), "#123456");
                tx.add(&parent, bar)?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap()
        .into_file();
    let dump = source.dump().unwrap();
    assert!(dump.warnings().is_empty());
    let (bars, plain): (Vec<_>, Vec<_>) = dump.items().iter().cloned().partition(|item| {
        item.kind
            .as_deref()
            .is_some_and(|kind| kind.eq_ignore_ascii_case("conditionalFormatting"))
    });
    assert_eq!(bars.len(), SHEETS);
    let charge = |items: &[litchi_ops::BatchItem<'static>], limit: Option<usize>| {
        let mut limits = SemanticLimits::builder();
        if let Some(limit) = limit {
            limits = limits.max_snapshot_bytes(limit).unwrap();
        }
        let options = EditOptions::new().semantic_limits(limits.build().unwrap());
        workbook()
            .batch_with_options(items, BatchMode::Atomic, options)
            .map(|edited| edited.diagnostics().snapshot_bytes())
    };
    let without = charge(&plain, None).unwrap();
    let with = charge(dump.items(), None).unwrap();
    assert!(with - without < SHEETS * 4096, "{without} {with}");
    assert!(charge(dump.items(), Some(with)).is_ok());
}

#[test]
fn negative_color_flag_recognizes_xml_whitespace_before_the_rule_id() {
    for space in [' ', '\t', '\r', '\n'] {
        let file = stored(|xml| {
            last_extension(&xml, |s| {
                s.replace(
                    "<x14:dataBar",
                    r#"<x14:dataBar negativeBarColorSameAsPositive="1""#,
                )
                .replace(" id=", &format!("{space}id="))
            })
        });
        assert_eq!(warnings(&file), 1, "separator {space:?}");
    }
}

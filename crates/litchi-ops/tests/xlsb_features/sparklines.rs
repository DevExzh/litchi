//! Sparkline group edits on Excel and newly created binary worksheets.

use super::*;
use litchi_ops::{Key, PropValue};

const FIRST: &str = "/Sheet3/sparkline[1]";
const SECOND: &str = "/Sheet3/sparkline[2]";

#[test]
fn excel_members_keep_their_own_ranges_and_share_their_format() {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsb");
    for eager in [false, true] {
        let file = reopen(&litchi_ops::open_bytes(bytes.to_vec()).unwrap(), eager);
        let before = file.to_bytes().unwrap();
        let node = file.get(FIRST).unwrap();
        let mut props = litchi_ops::Props::new();
        for p in node.view().format().unwrap() {
            props.push(Key::wire(p.key()), p.value().to_string());
        }
        assert_eq!(props.len(), 21);
        assert_eq!(file.set(FIRST, props).unwrap().to_bytes().unwrap(), before);
        let edit = file
            .edit(|tx| {
                tx.set(SECOND, props! {
                    Key::wire("location") => "H4", Key::wire("dataRange") => "'Sheet1'!$C$2:$C$4",
                    Key::wire("type") => "win-loss", Key::wire("color") => "accent2+tint-25",
                    Key::wire("lineWeight") => 1.5, Key::wire("highPoint") => false
                })?;
                Ok::<_, litchi_ops::Error>(())
            })
            .unwrap();
        let changed = reopen(edit.file(), eager);
        for path in [FIRST, SECOND] {
            assert_eq!(prop(&changed, path, "type").unwrap(), "winloss");
            assert_eq!(prop(&changed, path, "highPoint").unwrap(), "false");
            assert_eq!(prop(&changed, path, "color").unwrap(), "accent2+tint-25");
            assert_eq!(prop(&changed, path, "lineWeight").unwrap(), "1.5");
        }
        assert_eq!(prop(&changed, FIRST, "location").unwrap(), "F2");
        assert_eq!(prop(&changed, FIRST, "dataRange").unwrap(), "Sheet3!B2:E2");
        assert_eq!(prop(&changed, SECOND, "location").unwrap(), "H4");
        assert_eq!(
            prop(&changed, SECOND, "dataRange").unwrap(),
            "Sheet1!$C$2:$C$4"
        );
        assert_eq!(
            prop(&changed, "/Sheet3/sparkline[3]", "type").unwrap(),
            "column"
        );
        assert_eq!(
            edit.patch()
                .inverse()
                .apply(edit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            before
        );
        let one = changed.remove(FIRST).unwrap();
        assert_eq!(prop(&one, FIRST, "location").unwrap(), "H4");
        let rest = one.remove(FIRST).unwrap();
        assert_eq!(prop(&rest, FIRST, "location").unwrap(), "G2");
    }
}

#[test]
fn sparkline_insert_reset_remove_and_refused_edits() {
    let file = workbook()
        .set("/sheet[1]", props! {Key::wire("name") => "O'Brien & Co"})
        .unwrap();
    let node = || {
        NewNode::wire("sparkline")
            .prop(Key::wire("range"), "A1:A4")
            .prop(Key::wire("cell"), "B1")
            .prop(Key::wire("displayEmptyCellsAs"), "span")
    };
    let flags = [
        "markers",
        "highPoint",
        "lowPoint",
        "firstPoint",
        "lastPoint",
        "negative",
        "displayXAxis",
        "rightToLeft",
    ];
    let colors = [
        "negativeColor",
        "markersColor",
        "firstMarkerColor",
        "lastMarkerColor",
        "highMarkerColor",
        "lowMarkerColor",
    ];
    let mut new = node();
    for name in flags {
        new = new.prop(Key::wire(name), true);
    }
    for name in colors {
        new = new.prop(Key::wire(name), "#AABBCC");
    }
    let added = file.add("/sheet[1]", new).unwrap();
    let path = "/sheet[1]/sparkline[1]";
    assert_eq!(added.path.to_string(), path);
    for eager in [false, true] {
        let file = reopen(&added.file, eager);
        assert_eq!(
            prop(&file, path, "dataRange").unwrap(),
            "'O''Brien & Co'!A1:A4"
        );
        assert_eq!(prop(&file, path, "displayEmptyCellsAs").unwrap(), "span");
        for name in flags {
            assert_eq!(prop(&file, path, name).unwrap(), "true", "{name}");
        }
        for name in colors {
            assert_eq!(prop(&file, path, name).unwrap(), "#AABBCC", "{name}");
        }
        let dump = file.dump().unwrap();
        assert_eq!(
            dump.warnings()
                .iter()
                .filter(|w| w.message().contains("sparkline"))
                .count(),
            1
        );
        let before = file.to_bytes().unwrap();
        assert!(file.add("/sheet[1]", node()).is_err());
        for bad in [
            props! {Key::wire("cell") => "B1", Key::wire("location") => "C1"},
            props! {Key::wire("location") => "C1", Key::wire("ref") => "B1"},
            props! {Key::wire("lineWeight") => 1600, Key::wire("type") => "column"},
            props! {Key::wire("type") => "column", Key::wire("data") => "A1:B2"},
            props! {Key::wire("data") => "Missing!A1", Key::wire("markers") => false},
        ] {
            assert!(file.set(path, bad).is_err());
        }
        assert_eq!(file.to_bytes().unwrap(), before);
        for props in [
            props! {Key::wire("markers") => PropValue::Null, Key::wire("markersColor") => "#AABBCC"},
            props! {Key::wire("markersColor") => "#AABBCC", Key::wire("markers") => PropValue::Null},
        ] {
            let reset = file.set(path, props).unwrap();
            assert_eq!(prop(&reset, path, "markers").unwrap(), "false");
            assert_eq!(prop(&reset, path, "markersColor").unwrap(), "#AABBCC");
        }
        let removed = file.remove("/sheet[1]/sparkline[last()]").unwrap();
        assert_eq!(
            reopen(&removed, eager).query("sparkline").unwrap().count(),
            0
        );
    }
}

#[test]
fn matching_followup_keeps_the_add_and_undo_restores_the_original_package() {
    let start = workbook();
    let path = "/Sheet1/sparkline[1]";
    let edit = start
        .edit(|tx| {
            tx.add(
                "/Sheet1",
                NewNode::wire("sparkline")
                    .prop(Key::wire("data"), "A1")
                    .prop(Key::wire("location"), "D1"),
            )?;
            tx.set(
                path,
                props! {Key::wire("range") => "Sheet1!A1", Key::wire("lineWeight") => 0.75},
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert!(edit.diagnostics().changed());
    assert_eq!(prop(edit.file(), path, "dataRange").unwrap(), "Sheet1!A1");
    let back = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(back.to_bytes().unwrap(), start.to_bytes().unwrap());
}

#[test]
fn independent_adds_report_the_worksheet_group_limit() {
    let limit = litchi_xlsb::sparkline::Limits::DEFAULT.groups();
    let add = |row| {
        NewNode::wire("sparkline")
            .prop(Key::wire("range"), format!("A{row}:B{row}"))
            .prop(Key::wire("location"), format!("C{row}"))
    };
    let full = workbook()
        .edit(|tx| {
            for row in 1..=limit {
                tx.add("/Sheet1", add(row))?;
            }
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    let file = reopen(full.file(), false);
    let err = file.add("/Sheet1", add(limit + 1)).err().unwrap();
    assert_eq!(err.code(), Code::LimitExceeded);
    assert!(err.message().contains("sparkline groups"), "{err}");
    assert!(err.message().contains(&limit.to_string()), "{err}");
    assert_eq!(file.query("sparkline").unwrap().count(), limit);
}

#[test]
fn add_next_to_excel_extensions_preserves_existing_features() {
    for (bytes, sheet) in [
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb"
            )
            .as_slice(),
            "/sheet[1]",
        ),
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsb"
            )
            .as_slice(),
            "/sheet[2]",
        ),
        (
            include_bytes!("../../../../test-data/ooxml/xlsb/62815.xlsb").as_slice(),
            "/sheet[1]",
        ),
    ] {
        let source = litchi_ops::open_bytes(bytes.to_vec()).unwrap();
        let added = source
            .add(
                sheet,
                NewNode::wire("sparkline")
                    .prop(Key::wire("range"), "A1:C1")
                    .prop(Key::wire("location"), "XFA900"),
            )
            .unwrap();
        let path = added.path.to_string();
        let file = reopen(&added.file, false);
        assert_eq!(prop(&file, &path, "location").unwrap(), "XFA900");
        let removed = file.remove(path.as_str()).unwrap();
        assert_eq!(
            source.query("sparkline").unwrap().count(),
            removed.query("sparkline").unwrap().count()
        );
    }
}

#[test]
fn date_axis_needs_a_date_source_and_keeps_it_when_disabled() {
    use litchi_xlsb::sparkline::{Groups, Limits};

    let source = workbook();
    let node = || {
        NewNode::wire("sparkline")
            .prop(Key::wire("data"), "A1:A4")
            .prop(Key::wire("location"), "C1")
    };
    let err = source
        .add("/Sheet1", node().prop(Key::wire("dateAxis"), true))
        .err()
        .unwrap();
    assert_eq!(err.code(), Code::InvalidValue);
    let file = source.add("/Sheet1", node()).unwrap().file;
    let path = "/Sheet1/sparkline[1]";
    let err = file
        .set(path, props! {Key::wire("dateAxis") => true})
        .err()
        .unwrap();
    assert_eq!(err.code(), Code::InvalidValue);
    assert!(err.message().contains("date range"));

    let pkg = litchi_xlsb::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let mut native = pkg.edit_sparklines().unwrap();
    let mut groups = native.groups(0).unwrap().unwrap().into_vec();
    let dates = native.data_range(0, "B1:B4").unwrap();
    groups[0] = groups[0].clone().with_date_axis(dates);
    native
        .set(0, Groups::new(groups, Limits::DEFAULT).unwrap())
        .unwrap();
    let bytes = native.commit().unwrap().package().to_bytes().unwrap();
    let mut file = litchi_ops::open_bytes(bytes).unwrap();
    for flag in [false, true] {
        file = file
            .set(path, props! {Key::wire("dateAxis") => flag})
            .unwrap();
        assert_eq!(prop(&file, path, "dateAxis").unwrap(), flag.to_string());
    }
}

#[test]
fn filtered_sparkline_mutation_explains_the_supported_target() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsb")
            .to_vec(),
    )
    .unwrap();
    let err = file
        .set(
            "/Sheet3/sparkline[location=F3]",
            props! {Key::wire("markers") => true},
        )
        .err()
        .unwrap();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.message().contains("sparkline"));
}

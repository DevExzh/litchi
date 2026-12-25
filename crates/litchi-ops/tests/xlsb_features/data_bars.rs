//! Negative colour, axis and direction of classic data bars.

use super::{NewNode, prop, props, reopen, workbook};
use litchi_ops::{BatchMode, Code, File, Key, batch, open_bytes};

const BAR: &str = "/Sheet1/cf[1]";

fn bytes(file: &File) -> Vec<u8> {
    file.to_bytes().unwrap()
}

#[test]
fn add_extend_reopen_and_undo() {
    let plain = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("databar").prop(Key::wire("ref"), "C2:C8"),
        )
        .unwrap()
        .file;
    let before = bytes(&plain);
    let edit = plain
        .edit(|tx| {
            tx.set(
                BAR,
                props! {
                    Key::wire("axisPosition") => "none",
                    Key::wire("direction") => "leftToRight"
                },
            )?;
            tx.add(
                "/Sheet1",
                NewNode::wire("databar")
                    .prop(Key::wire("ref"), "D1:D9 F3")
                    .prop(Key::wire("minLength"), 0)
                    .prop(Key::wire("maxLength"), 100)
                    .prop(Key::wire("color"), "#C8DDEE")
                    .prop(Key::wire("negativeColor"), "#AA1122")
                    .prop(Key::wire("axisPosition"), "middle")
                    .prop(Key::wire("axisColor"), "#116699")
                    .prop(Key::wire("direction"), "rightToLeft"),
            )?;
            Ok::<_, litchi_ops::Error>(())
        })
        .unwrap();
    assert_eq!(
        bytes(&edit.patch().inverse().apply(edit.file()).unwrap()),
        before
    );
    let second = "/Sheet1/cf[2]";
    for eager in [true, false] {
        let file = reopen(edit.file(), eager);
        assert_eq!(prop(&file, BAR, "axisPosition").as_deref(), Some("none"));
        assert_eq!(prop(&file, BAR, "axisColor"), None);
        assert_eq!(
            prop(&file, BAR, "direction").as_deref(),
            Some("leftToRight")
        );
        for (key, value) in [("minLength", "0"), ("maxLength", "100")] {
            assert_eq!(prop(&file, second, key).as_deref(), Some(value));
            let same = file.set(second, props! {Key::wire(key) => value}).unwrap();
            assert_eq!(bytes(&same), bytes(&file), "{key}");
        }
        for (key, value) in [("minLength", "10"), ("maxLength", "90")] {
            let narrow = file.set(second, props! {Key::wire(key) => value}).unwrap();
            assert_eq!(prop(&narrow, second, key).as_deref(), Some(value));
            let back = narrow
                .set(
                    second,
                    props! {Key::wire("minLength") => 0, Key::wire("maxLength") => 100},
                )
                .unwrap();
            assert_eq!(prop(&back, second, "minLength").as_deref(), Some("0"));
            assert_eq!(prop(&back, second, "maxLength").as_deref(), Some("100"));
        }
        for (key, value) in [
            ("negativeColor", "#AA1122"),
            ("axisColor", "#116699"),
            ("axisPosition", "middle"),
            ("direction", "rightToLeft"),
        ] {
            assert_eq!(prop(&file, second, key).as_deref(), Some(value), "{key}");
            let same = file.set(second, props! {Key::wire(key) => value}).unwrap();
            assert_eq!(bytes(&same), bytes(&file), "{key}");
        }
        for conflict in [
            props! {Key::wire("axisPosition") => "none", Key::wire("axisColor") => "#116699"},
            props! {Key::wire("axisColor") => "#116699", Key::wire("axisPosition") => "none"},
            props! {Key::wire("direction") => "context", Key::wire("Direction") => "context"},
        ] {
            assert!(file.set(second, conflict).is_err());
        }
        for keys in [
            props! {Key::wire("axisPosition") => "automatic", Key::wire("axisColor") => "#AABBCC"},
            props! {Key::wire("axisColor") => "#AABBCC", Key::wire("axisPosition") => "automatic"},
        ] {
            let shown = file.set(BAR, keys).unwrap();
            assert_eq!(prop(&shown, BAR, "axisColor").as_deref(), Some("#AABBCC"));
            assert_eq!(
                prop(&shown, second, "axisColor").as_deref(),
                Some("#116699")
            );
        }
    }
}

#[test]
fn classic_changes_and_removal_carry_the_extension() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("databar")
                .prop(Key::wire("ref"), "C2:C8")
                .prop(Key::wire("negativeColor"), "#AA1122"),
        )
        .unwrap()
        .file;
    let moved = file
        .set(
            BAR,
            props! {Key::wire("ref") => "E2:E8", Key::wire("color") => "#00FF00"},
        )
        .unwrap();
    for eager in [true, false] {
        let moved = reopen(&moved, eager);
        assert_eq!(prop(&moved, BAR, "ref").as_deref(), Some("E2:E8"));
        assert_eq!(prop(&moved, BAR, "color").as_deref(), Some("#00FF00"));
        assert_eq!(
            prop(&moved, BAR, "negativeColor").as_deref(),
            Some("#AA1122")
        );
        let removed = moved.remove(BAR).unwrap();
        assert_eq!(removed.query("cf").unwrap().count(), 0);
        // Nothing of the extension stays behind: a new bar has none.
        let again = removed
            .add("/Sheet1", NewNode::wire("databar"))
            .unwrap()
            .file;
        assert_eq!(prop(&again, BAR, "negativeColor"), None);
    }
}

#[test]
fn a_batch_changes_a_value_and_changes_it_back() {
    let input = br##"[
      {"command":"add","parent":"/Sheet1","type":"databar","props":{"negativeColor":"#FF0000"}},
      {"command":"set","path":"/Sheet1/cf[1]","props":{"negativeColor":"#00FF00"}},
      {"command":"set","path":"/Sheet1/cf[1]","props":{"negativeColor":"#FF0000"}},
      {"command":"set","path":"/Sheet1/cf[1]","props":{"negativeColor":"#FF0000"}},
      {"command":"set","path":"/Sheet1/cf[1]","props":{"axisColor":"#C0FFEE"}}
    ]"##;
    let items = batch::from_bytes(input, &batch::SourceLimits::default()).unwrap();
    let edited = workbook().batch(&items, BatchMode::Atomic).unwrap();
    for (item, changed) in edited.value().iter().zip([true, true, true, false, true]) {
        assert!(
            matches!(item, litchi_ops::ItemResult::Applied(applied) if applied.changed == changed)
        );
    }
    let file = edited.file();
    assert_eq!(prop(file, BAR, "negativeColor").as_deref(), Some("#FF0000"));
    assert_eq!(prop(file, BAR, "axisColor").as_deref(), Some("#C0FFEE"));
}

#[test]
fn other_rules_refuse_bar_settings_by_name() {
    let file = workbook()
        .add(
            "/Sheet1",
            NewNode::wire("colorscale").prop(Key::wire("ref"), "C2:C8"),
        )
        .unwrap()
        .file;
    let error = file
        .set(BAR, props! {Key::wire("AxisColor") => "#C0FFEE"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("AxisColor"));
}

#[test]
fn bars_that_excel_saved_change_in_place() {
    let source = include_bytes!(
        "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb"
    );
    let file = open_bytes(source.to_vec()).unwrap();
    let mut seen = 0;
    let paths: Vec<_> = file
        .query("cf")
        .unwrap()
        .map(|node| node.unwrap().path().to_string())
        .collect();
    for path in paths {
        if prop(&file, &path, "negativeColor").is_none() {
            continue;
        }
        seen += 1;
        for key in ["negativeColor", "axisColor", "axisPosition", "direction"] {
            let Some(value) = prop(&file, &path, key) else {
                continue;
            };
            let same = file
                .set(&path, props! {Key::wire(key) => value.as_str()})
                .unwrap();
            assert_eq!(bytes(&same), source, "{path} {key} {value}");
        }
        let edited = file
            .set(&path, props! {Key::wire("negativeColor") => "#123456"})
            .unwrap();
        let edited = reopen(&edited, true);
        assert_eq!(
            prop(&edited, &path, "negativeColor").as_deref(),
            Some("#123456")
        );
        assert_eq!(
            prop(&edited, &path, "axisColor"),
            prop(&file, &path, "axisColor")
        );
    }
    assert!(seen > 0);
}

/// Excel does not open a sheet whose extension records directly follow a
/// classic conditional format.
#[test]
fn extensions_do_not_directly_follow_a_classic_format() {
    use litchi_xlsb::raw::{Limits, Records, kind};
    let bar = |reference: &'static str| {
        NewNode::wire("databar")
            .prop(Key::wire("ref"), reference)
            .prop(Key::wire("negativeColor"), "#AA1122")
    };
    let mut file = litchi_ops::create(super::FileFormat::Xlsb).unwrap();
    for reference in ["A1:A4", "B1:B4"] {
        file = file.add("/Sheet1", bar(reference)).unwrap().file;
        let package = litchi_opc::OpcPackage::from_vec(
            file.to_bytes().unwrap(),
            litchi_opc::SourceLimits::default(),
        )
        .unwrap();
        let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
        let kinds: Vec<_> = Records::new(package.get_part(&uri).unwrap().blob(), Limits::DEFAULT)
            .map(|record| record.unwrap().kind())
            .collect();
        let after = kinds
            .iter()
            .rposition(|kind| *kind == kind::END_COND_FORMATTING)
            .unwrap();
        assert_eq!(
            kinds[after + 1..after + 3],
            [kind::PRINT_OPTIONS, kind::FRT_BEGIN]
        );
        let options = kinds.iter().filter(|kind| **kind == kind::PRINT_OPTIONS);
        assert_eq!(options.count(), 1);
    }
}

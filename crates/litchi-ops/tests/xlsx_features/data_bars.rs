//! Linked classic and Office 2010 data bars through the unified editor.
use super::{NewNode, prop, props, reopen, workbook};
use litchi_ops::{BatchMode, Key, batch};

#[path = "data_bars/stored.rs"]
mod stored;

#[test]
fn add_extend_reopen_and_undo() {
    for name in ["databar", "conditionalformatting"] {
        let plain = workbook()
            .add(
                "/Sheet1",
                NewNode::wire("databar").prop(Key::wire("ref"), "C2:C8"),
            )
            .unwrap()
            .file;
        let before = plain.to_bytes().unwrap();
        let edit = plain
            .edit(|tx| {
                let hide = props! {
                    Key::wire("axisPosition") => "none",
                    Key::wire("direction") => "leftToRight"
                };
                tx.set("/Sheet1/conditionalFormatting[1]", hide)?;
                let bar = NewNode::wire(name)
                    .prop(Key::wire("ref"), "D1:D9 F3")
                    .prop(Key::wire("min"), "percent:15")
                    .prop(Key::wire("max"), "formula:$A$2")
                    .prop(Key::wire("minLength"), 0)
                    .prop(Key::wire("maxLength"), 100)
                    .prop(Key::wire("color"), "#C8DDEE")
                    .prop(Key::wire("negativeColor"), "#AA1122")
                    .prop(Key::wire("axisPosition"), "middle")
                    .prop(Key::wire("axisColor"), "#116699")
                    .prop(Key::wire("direction"), "rightToLeft");
                tx.add("/Sheet1", bar)?;
                Ok::<_, litchi_ops::Error>(())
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
        let first = "/Sheet1/cf[1]";
        let second = "/Sheet1/cf[2]";
        for eager in [true, false] {
            let file = reopen(edit.file(), eager);
            assert_eq!(prop(&file, first, "axisPosition").as_deref(), Some("none"));
            assert_eq!(prop(&file, first, "axisColor"), None);
            assert_eq!(
                prop(&file, first, "direction").as_deref(),
                Some("leftToRight")
            );
            assert_eq!(prop(&file, second, "minLength").as_deref(), Some("0"));
            assert_eq!(prop(&file, second, "maxLength").as_deref(), Some("100"));
            for (key, value) in [
                ("negativeColor", "#AA1122"),
                ("axisColor", "#116699"),
                ("axisPosition", "middle"),
                ("direction", "rightToLeft"),
            ] {
                assert_eq!(prop(&file, second, key).as_deref(), Some(value));
                assert_eq!(
                    file.set(second, props! {Key::wire(key)=>value})
                        .unwrap()
                        .to_bytes()
                        .unwrap(),
                    file.to_bytes().unwrap()
                );
            }
            for conflict in [
                props! {Key::wire("axisPosition")=>"none",Key::wire("axisColor")=>"#116699"},
                props! {Key::wire("axisColor")=>"#116699",Key::wire("axisPosition")=>"none"},
                props! {Key::wire("direction")=>"context",Key::wire("Direction")=>"context"},
                props! {Key::wire("direction")=>"rtl", Key::wire("axisColor")=>"#111111"},
            ] {
                assert!(file.set(second, conflict).is_err());
            }
            for keys in [
                props! {Key::wire("axisPosition")=>"automatic",Key::wire("axisColor")=>"#AABBCC"},
                props! {Key::wire("axisColor")=>"#AABBCC",Key::wire("axisPosition")=>"automatic"},
            ] {
                let shown = file.set(first, keys).unwrap();
                assert_eq!(prop(&shown, first, "axisColor").as_deref(), Some("#AABBCC"));
                assert_eq!(
                    prop(&shown, second, "axisColor").as_deref(),
                    Some("#116699")
                );
            }
        }
    }
}

#[test]
fn batch_preserves_each_change_and_replays() {
    let input=br##"[
      {"command":"add","parent":"/Sheet1","type":"databar","props":{"negativeColor":"#FF0000"}},
      {"command":"set","path":"/Sheet1/cf[1]","props":{"negativeColor":"#FF0000"}},
      {"command":"add","parent":"/Sheet1","type":"conditionalFormatting","props":{"direction":"rightToLeft","ref":"C2:C4"}},
      {"command":"set","path":"/Sheet1/cf[1]","props":{"axisColor":"#C0FFEE"}}
    ]"##;
    let items = batch::from_bytes(input, &batch::SourceLimits::default()).unwrap();
    let edited = workbook().batch(&items, BatchMode::Atomic).unwrap();
    for (item, changed) in edited.value().iter().zip([true, false, true, true]) {
        assert!(
            matches!(item,litchi_ops::ItemResult::Applied(applied) if applied.changed==changed)
        );
    }
    assert_eq!(
        prop(edited.file(), "/Sheet1/cf[1]", "axisColor").as_deref(),
        Some("#C0FFEE")
    );
    assert_eq!(
        prop(edited.file(), "/Sheet1/cf[2]", "direction").as_deref(),
        Some("rightToLeft")
    );
    let dump = edited.file().dump().unwrap();
    let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(
        prop(replay.file(), "/Sheet1/cf[2]", "direction").as_deref(),
        Some("rightToLeft")
    );
}

#[test]
fn dump_warns_once_and_keeps_replayable_bars_on_the_same_sheet() {
    let file = litchi_ops::open_bytes(
        include_bytes!(
            "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsx"
        )
        .to_vec(),
    )
    .unwrap();
    let mixed = file
        .add(
            "/sheet[1]",
            NewNode::wire("databar").prop(Key::wire("axisColor"), "#123456"),
        )
        .unwrap()
        .file;
    for eager in [false, true] {
        for source in [&file, &mixed] {
            let dump = reopen(source, eager).dump().unwrap();
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|w| w.message().contains("data bars"))
                    .count(),
                1
            );
        }
        let dump = reopen(&mixed, eager).dump().unwrap();
        let replay = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
        // Seven classic rules now precede the appended linked bar.
        assert_eq!(
            prop(replay.file(), "/sheet[1]/cf[1]", "type").as_deref(),
            Some("formula")
        );
        assert_eq!(
            prop(replay.file(), "/sheet[1]/cf[8]", "axisColor").as_deref(),
            Some("#123456")
        );
    }
}

pub(super) fn check_rule_replay(file: &litchi_ops::File, count: usize) {
    let dump = file.dump().unwrap();
    let replay = workbook()
        .batch(dump.items(), BatchMode::Atomic)
        .unwrap();
    assert_eq!(replay.file().query("cf").unwrap().count(), count);
    assert_eq!(dump.items(), replay.file().dump().unwrap().items());
    for i in 1..=count {
        let path = format!("/Sheet1/cf[{i}]");
        for key in [
            "priority",
            "type",
            "ref",
            "fill",
            "operator",
            "formula",
            "value",
            "value2",
            "text",
            "color",
            "midpoint",
            "iconset",
            "period",
            "font.bold",
            "reverse",
            "rank",
            "bottom",
            "percent",
        ] {
            assert_eq!(
                prop(file, &path, key),
                prop(replay.file(), &path, key),
                "{path} {key}"
            );
        }
    }
}

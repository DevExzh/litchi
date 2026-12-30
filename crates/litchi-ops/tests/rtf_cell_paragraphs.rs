//! Cell paragraph addresses and exact-source RTF updates.
#![cfg(feature = "rtf")]

use litchi_core::FileFormat;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchMode, File, ItemResult, NewNode, Props, batch, create, open_bytes};

const WORD: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/word/word-rtf-table-grid.rtf");
const CELL: &str = "/body/tbl[1]/tr[1]/tc[1]";
const P: &str = "/body/tbl[1]/tr[1]/tc[1]/p[1]";
const RUN: &str = "/body/tbl[1]/tr[1]/tc[1]/p[1]/r[1]";
const NEXT: &str = "/body/tbl[1]/tr[1]/tc[2]/p[1]";

fn inputs() -> [File; 2] {
    let added = create(FileFormat::Rtf)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("table")
                .with_props(Props::from_wire([("data", "Key,Value;Item,42")]))
                .unwrap(),
        )
        .unwrap();
    [added.file, open_bytes(WORD.to_vec()).unwrap()]
}

fn text(file: &File, path: &str) -> String {
    let node = file.get(path).unwrap();
    assert_eq!(node.path().to_string(), path);
    node.view().text().unwrap().unwrap().into_owned()
}

fn prop(file: &File, path: &str, key: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .unwrap()
        .to_string()
}

#[test]
fn cell_addresses_keep_their_row_and_column() {
    for file in inputs() {
        assert_eq!(text(&file, RUN), "Key");
        assert_eq!(text(&file, NEXT), "Value");
        let paths = file
            .query("tc > p > r")
            .unwrap()
            .map(|n| n.unwrap().path().to_string())
            .collect::<Vec<_>>();
        assert_eq!(paths.len(), 4);
        assert_eq!(paths[0], RUN);
        assert_eq!(file.query(&format!("{CELL}/p")).unwrap().count(), 1);
        let original = file.to_bytes().unwrap();
        for target in [P, RUN] {
            let same = file
                .set(target, Props::from_wire([("text", "Key")]))
                .unwrap();
            assert!(same.to_bytes().unwrap() == original);
            let changed = file
                .set(target, Props::from_wire([("text", "Changed")]))
                .unwrap();
            assert_eq!(text(&changed, P), "Changed");
            assert_eq!(text(&changed, NEXT), "Value");
            let before = String::from_utf8(original.clone()).unwrap();
            let changed = String::from_utf8(changed.to_bytes().unwrap()).unwrap();
            let (head, tail) = before.split_once("Key").unwrap();
            assert!(changed.starts_with(head) && changed.ends_with(tail));
        }
    }
}

#[test]
fn edit_insert_remove_replay_and_undo() {
    for file in inputs() {
        let json = format!(
            r#"[
            {{"command":"set","path":"{RUN}","props":{{"bold":true,"text":"One"}}}},
            {{"command":"add","parent":"{CELL}","type":"paragraph","props":{{"text":"Two"}}}},
            {{"command":"add","parent":"{P}","type":"run","props":{{"text":"Three","italic":true}}}},
            {{"command":"set","path":"{P}","props":{{"align":"center"}}}}
        ]"#
        );
        let items = batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let changed = file.batch(&items, mode).unwrap();
            assert!(
                changed
                    .patch()
                    .inverse()
                    .apply(changed.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == file.to_bytes().unwrap()
            );
            let saved = open_bytes(changed.file().to_bytes().unwrap()).unwrap();
            assert_eq!(text(&saved, CELL), "OneThree\nTwo");
            assert_eq!(text(&saved, NEXT), "Value");
            assert_eq!(prop(&saved, P, "align"), "center");
            assert_eq!(prop(&saved, NEXT, "align"), "left");
            assert_eq!(prop(&saved, RUN, "bold"), "true");
            let dump = saved.dump().unwrap();
            let replay = create(FileFormat::Rtf)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(text(replay.file(), CELL), text(&saved, CELL));
            let removed = saved.remove(&format!("{P}/r[2]")).unwrap();
            let removed = removed.remove(&format!("{CELL}/p[2]")).unwrap();
            assert_eq!(prop(&removed, NEXT, "align"), "left");
            assert_eq!(text(&removed, CELL), "One");
        }
    }
}

#[test]
fn cell_warnings_keep_supported_properties() {
    for file in inputs() {
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let options = Options::new().mode(mode).unsupported(Unsupported::Warn);
            for props in [
                r#""text":"New","WiDth":"12pt""#,
                r#""WiDth":"12pt","text":"New""#,
            ] {
                let json = format!(r#"[{{"command":"set","path":"{RUN}","props":{{{props}}}}}]"#);
                let items =
                    batch::from_bytes(json.as_bytes(), &batch::SourceLimits::default()).unwrap();
                let result = file.batch_with(&items, &options).unwrap();
                let ItemResult::Applied(item) = &result.value()[0] else {
                    panic!("expected a warning")
                };
                assert_eq!(item.warnings[0].property_wire(), Some("WiDth"));
                assert_eq!(text(result.file(), CELL), "New");
            }
        }
    }
}

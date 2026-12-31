use super::*;
use litchi_ops::{
    ItemResult,
    batch::{Options, Unsupported},
};

const SAMPLE: &[u8] = br"{\rtf1\trowd\cellx5000\pard\intbl Outer\par\pard\intbl\itap2 Inner\nestcell{\*\nesttableprops\itap2\trowd\cellx1000\nestrow}\pard\intbl\itap1 Tail\cell\row}";
const WORD: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/word/word-tables-layout.rtf");

#[test]
fn nested_text_changes_only_the_chosen_source_range() {
    for (src, outer, inner, old) in [
        (
            SAMPLE,
            "/body/tbl[1]/tr[1]/tc[1]",
            "/tbl[1]/tr[1]/tc[1]",
            "Inner",
        ),
        (
            WORD,
            "/body/tbl[1]/tr[4]/tc[4]",
            "/tbl[1]/tr[1]/tc[2]",
            "N2",
        ),
    ] {
        let file = open_bytes(src).unwrap();
        let path = format!("{outer}{inner}");
        assert_eq!(
            file.get(&path).unwrap().view().text().unwrap().unwrap(),
            old
        );
        let at = src
            .windows(old.len() + 9)
            .position(|w| {
                w.starts_with(old.as_bytes()) && w[old.len()..].starts_with(br"\nestcell")
            })
            .unwrap();
        let mut expected = src.to_vec();
        expected.splice(at..at + old.len(), b"Changed".iter().copied());
        let text = |s: &'static str| Props::from_wire([("text", s)]);
        let changed = file.set(&path, text("Changed")).unwrap();
        assert_eq!(changed.to_bytes().unwrap(), expected);
        assert_eq!(
            changed
                .set(&path, text("Changed"))
                .unwrap()
                .to_bytes()
                .unwrap(),
            expected
        );
        let mut item = BatchItem::new("set");
        item.path = Some(path.clone().into());
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            item.props = Some(Props::from_wire([("text", "Changed"), ("fiLL", "010203")]));
            let result = file
                .batch_with(
                    [&item],
                    &Options::new().mode(mode).unsupported(Unsupported::Warn),
                )
                .unwrap();
            let ItemResult::Applied(done) = &result.value()[0] else {
                panic!("expected nested text")
            };
            assert_eq!(done.warnings[0].property_wire(), Some("fiLL"));
            assert_eq!(result.file().to_bytes().unwrap(), expected);
            assert_eq!(
                result
                    .patch()
                    .inverse()
                    .apply(result.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                src
            );
            item.props = Some(text("Changed"));
            let mut back = item.clone();
            back.props = Some(text(old));
            assert_eq!(
                file.batch([&item, &back], mode)
                    .unwrap()
                    .file()
                    .to_bytes()
                    .unwrap(),
                src
            );
        }
    }
}

#[test]
fn nested_cells_have_addresses_below_their_parent() {
    let file = open_bytes(SAMPLE).unwrap();
    let mut cells = file.query("tc > tbl > tr > tc").unwrap();
    let cell = cells.next().unwrap().unwrap();
    assert_eq!(cell.view().text().unwrap().unwrap(), "Inner");
    assert!(cells.next().is_none());
    let path = "/body/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]/tc[1]";
    let empty = file.set(path, Props::from_wire([("text", "")])).unwrap();
    let again = empty
        .set(path, Props::from_wire([("text", "Inner")]))
        .unwrap();
    assert_eq!(again.to_bytes().unwrap(), SAMPLE);
}

#[test]
fn change_inner_format_and_text_in_either_order() {
    for (src, path) in [
        (SAMPLE, "/body/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]/tc[1]"),
        (WORD, "/body/tbl[1]/tr[4]/tc[4]/tbl[1]/tr[1]/tc[2]"),
    ] {
        let file = open_bytes(src).unwrap();
        for props in [
            [("text", "Revised"), ("valign", "bottom")],
            [("valign", "bottom"), ("text", "Revised")],
        ] {
            let change = file
                .edit(|e| e.set(path, Props::from_wire(props)))
                .unwrap_or_else(|e| panic!("{}", e.message()));
            let after = change.file();
            let node = after.get(path).unwrap();
            assert_eq!(node.view().text().unwrap().unwrap(), "Revised");
            let value = node
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "valign")
                .unwrap()
                .to_string();
            assert!(value.contains("bottom"));
            assert_eq!(
                after
                    .set(path, Props::from_wire(props))
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                after.to_bytes().unwrap()
            );
            assert_eq!(
                change
                    .patch()
                    .inverse()
                    .apply(after)
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                src
            );
        }
    }
}

#[test]
fn inner_siblings_and_deeper_cells_keep_their_own_source_positions() {
    let bytes=br"{\rtf1\trowd\cellx5000\pard\intbl Outer\par\pard\intbl\itap2 First\par\pard\intbl\itap3 Deep\nestcell{\*\nesttableprops\itap3\trowd\cellx500\nestrow}\pard\intbl\itap2 Tail\nestcell{\*\nesttableprops\itap2\trowd\cellx1000\nestrow}\pard\intbl\itap1 Between\par\pard\intbl\itap2 Second\nestcell{\*\nesttableprops\itap2\trowd\cellx1000\nestrow}\pard\intbl\itap1 End\cell\row}";
    let f = open_bytes(bytes.as_slice()).unwrap();
    let outer = "/body/tbl[1]/tr[1]/tc[1]";
    let deep = format!("{outer}/tbl[1]/tr[1]/tc[1]/tbl[1]/tr[1]/tc[1]");
    let second = format!("{outer}/tbl[2]/tr[1]/tc[1]");
    let f = f
        .set(&deep, Props::from_wire([("text", "Deeply")]))
        .unwrap();
    let f = f
        .set(&second, Props::from_wire([("text", "Replaced")]))
        .unwrap();
    let expected = std::str::from_utf8(bytes)
        .unwrap()
        .replace("Deep", "Deeply")
        .replace("Second", "Replaced");
    assert_eq!(f.to_bytes().unwrap(), expected.as_bytes());
    let parent = format!("{outer}/tbl[1]/tr[1]/tc[1]");
    let formatted = f
        .set(&parent, Props::from_wire([("valign", "bottom")]))
        .unwrap();
    assert_eq!(
        formatted.to_bytes().unwrap(),
        expected
            .replacen(r"\cellx1000\nestrow", r"\clvertalb\cellx1000\nestrow", 1)
            .as_bytes()
    );
}

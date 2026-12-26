//! The forms of `merge` on ranges, cells and sheets.

use super::{NewNode, prop, reopen, workbook};
use litchi_ops::batch::{BatchItem, BatchMode, Options, Unsupported};
use litchi_ops::{Code, File, Key, Props};

type Pairs = &'static [(&'static str, &'static str)];

fn put(file: &File, path: &str, pairs: Pairs) -> litchi_ops::Result<File> {
    file.set(path, Props::from_wire(pairs.iter().copied()))
}

/// Every merged range, with both ways of opening the file.
fn merges(file: &File) -> Vec<String> {
    let list = |eager| {
        reopen(file, eager)
            .query("mergecell")
            .unwrap()
            .map(|node| {
                let node = node.unwrap();
                let mut view = node.view().format().unwrap();
                view.find(|prop| prop.key() == "ref")
                    .unwrap()
                    .value()
                    .to_string()
            })
            .collect::<Vec<_>>()
    };
    let read = list(true);
    assert_eq!(read, list(false));
    read
}

#[test]
fn lists_words_and_targets() {
    let file = workbook();
    let source = file.to_bytes().unwrap();
    for (path, merge) in [
        ("/Sheet1", "D4:E5, a1:B1,D4:E5"),
        ("/Sheet1/C9", "A1:B1,D4:E5"),
    ] {
        let merged = file
            .set(path, Props::from_wire([("Merge", merge)]))
            .unwrap();
        assert_eq!(merges(&merged), ["A1:B1", "D4:E5"], "{path}");
        // Repeating a list, or a part of it, changes nothing.
        for again in [merge, "A1:B1"] {
            let same = merged
                .set(path, Props::from_wire([("merge", again)]))
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), merged.to_bytes().unwrap());
        }
    }
    let merged = put(&file, "/Sheet1", &[("merge", "A1:B1,D4:E5,D6:E6,H1:H9")]).unwrap();
    // Every merge inside a range, but not one that it only touches.
    let swept = put(&merged, "/Sheet1/A1:H8", &[("merge", "SWEEP")]).unwrap();
    assert_eq!(merges(&swept), ["H1:H9"]);
    // The first cell of a merge removes it. A covered cell does not.
    let covered = put(&merged, "/Sheet1/E4", &[("merge", "false")]).unwrap();
    assert_eq!(covered.to_bytes().unwrap(), merged.to_bytes().unwrap());
    let anchor = put(&merged, "/Sheet1/D4", &[("merge", "unmerge")]).unwrap();
    assert_eq!(merges(&anchor), ["A1:B1", "H1:H9", "D6:E6"]);
    let exact = put(&merged, "/Sheet1/D4:E5", &[("merge", "no")]).unwrap();
    assert_eq!(merges(&exact), ["A1:B1", "H1:H9", "D6:E6"]);
    let edit = file
        .edit(|tx| {
            tx.set("/Sheet1", Props::from_wire([("merge", "A1:B1,D4:E5")]))?;
            tx.set("/Sheet1/D4", Props::from_wire([("merge", "none")]))?;
            tx.set("/Sheet1", Props::from_wire([("merge", "D4:E5")]))
        })
        .unwrap();
    assert_eq!(merges(edit.file()), ["A1:B1", "D4:E5"]);
    let undone = edit.patch().inverse().apply(edit.file()).unwrap();
    assert_eq!(undone.to_bytes().unwrap(), source);
}

#[test]
fn a_merge_shares_a_command_with_other_properties() {
    let file = workbook();
    let done = put(
        &file,
        "/Sheet1/A1:C1",
        &[("bold", "true"), ("merge", "yes")],
    )
    .unwrap();
    assert_eq!(merges(&done), ["A1:C1"]);
    assert_eq!(
        prop(&done, "/Sheet1/C1", "font.bold").as_deref(),
        Some("true")
    );
    let orders: [Pairs; 2] = [
        &[("merge", "A1:B1"), ("value", "Title")],
        &[("value", "Title"), ("merge", "A1:B1")],
    ];
    for pairs in orders {
        let done = put(&file, "/Sheet1/A1", pairs).unwrap();
        assert_eq!(merges(&done), ["A1:B1"]);
        assert_eq!(prop(&done, "/Sheet1/A1", "merge").as_deref(), Some("A1:B1"));
        // The value of a merge that is there already can change with it.
        let again = put(&done, "/Sheet1/A1", pairs).unwrap();
        assert_eq!(again.to_bytes().unwrap(), done.to_bytes().unwrap());
    }
    let renamed = put(
        &file,
        "/Sheet1",
        &[
            ("name", "Plan"),
            ("merge", "B2:C3"),
            ("tabColor", "#112233"),
        ],
    )
    .unwrap();
    assert_eq!(merges(&renamed), ["B2:C3"]);
    assert!(renamed.get("/Plan").is_ok());
    let added = file
        .add(
            "/Sheet1",
            NewNode::wire("cell")
                .prop(Key::wire("ref"), "C3")
                .prop(Key::wire("value"), "x")
                .prop(Key::wire("merge"), "C3:D3"),
        )
        .unwrap();
    assert_eq!(merges(&added.file), ["C3:D3"]);
}

#[test]
fn refused_merges_change_nothing() {
    let file = put(&workbook(), "/Sheet1/A1:B2", &[("merge", "true")]).unwrap();
    let refused: &[(&str, Pairs, Code)] = &[
        ("/Sheet1", &[("merge", "true")], Code::UnsupportedElement),
        ("/Sheet1", &[("merge", "false")], Code::UnsupportedElement),
        ("/Sheet1/D1", &[("merge", "true")], Code::UnsupportedElement),
        (
            "/Sheet1/D1",
            &[("merge", "sweep")],
            Code::UnsupportedElement,
        ),
        ("/Sheet1/D1:D1", &[("merge", "true")], Code::InvalidValue),
        ("/Sheet1/D1:E1", &[("merge", "D1:F1")], Code::InvalidValue),
        ("/Sheet1", &[("merge", "D1:E1,D1")], Code::InvalidValue),
        ("/Sheet1", &[("merge", "D1:E1,,F1:G1")], Code::InvalidValue),
        ("/Sheet1", &[("merge", "D1:E1,E1:F1")], Code::InvalidValue),
        ("/Sheet1", &[("merge", "B2:C3")], Code::InvalidValue),
        ("/Sheet1", &[("merge", "nowhere")], Code::InvalidValue),
        (
            "/Sheet1/D1",
            &[("merge", "D1:E1"), ("Merge", "D1:E1")],
            Code::InvalidArgument,
        ),
    ];
    for &(path, pairs, code) in refused {
        let error = put(&file, path, pairs).unwrap_err();
        assert_eq!(error.code(), code, "{path} {pairs:?}: {error}");
        assert_eq!(
            error
                .property_wire()
                .map(str::to_ascii_lowercase)
                .as_deref(),
            Some("merge"),
            "{path} {pairs:?}"
        );
    }
    // Content for a cell that the same command covers.
    let covered: [(&str, Pairs); 2] = [
        ("/Sheet1/D1:E1", &[("merge", "true"), ("value", "x")]),
        ("/Sheet1/E1", &[("merge", "D1:E1"), ("value", "x")]),
    ];
    for (path, pairs) in covered {
        let error = put(&file, path, pairs).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability, "{path}");
    }
}

#[test]
fn dumps_and_batches_keep_merges() {
    let file = workbook();
    let list: Vec<String> = (1..=300).map(|row| format!("B{row}:C{row}")).collect();
    let merged = file
        .edit(|tx| {
            tx.set("/Sheet1", Props::from_wire([("merge", list.join(","))]))?;
            tx.set("/Sheet1/B2", Props::from_wire([("value", "kept")]))?;
            tx.set(
                "/Sheet1/E1:F2",
                Props::from_wire([("merge", "true"), ("fill", "#FFFF00")]),
            )
        })
        .unwrap();
    let mut expected = list;
    expected.insert(1, "E1:F2".to_owned());
    assert_eq!(merges(merged.file()), expected);
    let dump = merged.file().dump().unwrap();
    let replayed = file.batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(merges(replayed.file()), expected);
    assert_eq!(
        prop(replayed.file(), "/Sheet1/B2", "merge").as_deref(),
        Some("B2:C2")
    );
    // An unsupported key does not take the merge with it.
    let mut item = BatchItem::new("set");
    item.path = Some("/Sheet1/H1:I1".into());
    item.props = Some(Props::from_wire([("merge", "true"), ("numfmtx", "0")]));
    let options = Options::new().unsupported(Unsupported::Warn);
    let done = file
        .batch_with(std::slice::from_ref(&item), &options)
        .unwrap();
    assert_eq!(merges(done.file()), ["H1:I1"]);
}

/// Excel cannot open a workbook with a merge that touches a table.
#[test]
fn a_merge_that_touches_a_table_is_refused() {
    let file = [("A1", "Head"), ("B1", "Other"), ("A2", "1")].iter().fold(
        workbook(),
        |file, (cell, value)| {
            let path = format!("/Sheet1/{cell}");
            file.set(path.as_str(), Props::from_wire([("value", *value)]))
                .unwrap()
        },
    );
    let file = file
        .edit(|tx| {
            tx.add(
                "/Sheet1",
                NewNode::wire("table").prop(Key::wire("ref"), "A1:B3"),
            )
            .map(|_| ())
        })
        .unwrap();
    let file = file.file();
    let source = file.to_bytes().unwrap();
    for range in ["A2:B2", "A1:B1", "B3:C3"] {
        let first = range.split(':').next().unwrap();
        for (path, merge) in [
            (format!("/Sheet1/{range}"), "true"),
            (format!("/Sheet1/{first}"), range),
            ("/Sheet1".to_owned(), range),
        ] {
            let error = file
                .set(path.as_str(), Props::from_wire([("merge", merge)]))
                .unwrap_err();
            assert_eq!(error.code(), Code::UnsupportedCapability, "{path}");
            let message = error.message();
            assert!(
                message.contains(range) && message.contains("A1:B3"),
                "{message}"
            );
        }
    }
    assert_eq!(file.to_bytes().unwrap(), source);
    let beside = put(file, "/Sheet1", &[("merge", "C1:D3,A4:B4")]).unwrap();
    assert_eq!(merges(&beside), ["C1:D3", "A4:B4"]);
}

#[test]
fn a_dump_keeps_content_under_a_merge() {
    let file = workbook()
        .edit(|tx| {
            for (path, key, value) in [
                ("/Sheet1/A1", "value", "1"),
                ("/Sheet1/B1", "value", "x"),
                ("/Sheet1/A2", "value", "2"),
                ("/Sheet1/B2", "formula", "SUM(A1)"),
                ("/Sheet1/A1:B1", "merge", "true"),
                ("/Sheet1/A2:B2", "merge", "true"),
            ] {
                tx.set(path, Props::from_wire([(key, value)]))?;
            }
            Ok(())
        })
        .unwrap();
    let dump = file.file().dump().unwrap();
    let replayed = workbook().batch(dump.items(), BatchMode::Atomic).unwrap();
    assert_eq!(merges(replayed.file()), ["A1:B1", "A2:B2"]);
    let again = replayed.file().dump().unwrap();
    assert_eq!(
        serde_json::to_string(again.items()).unwrap(),
        serde_json::to_string(dump.items()).unwrap()
    );
    let formula = prop(replayed.file(), "/Sheet1/B2", "formula");
    assert_eq!(formula, prop(file.file(), "/Sheet1/B2", "formula"));
    assert!(formula.is_some());
}

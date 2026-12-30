//! Reference lines remain independent of ordinary data series.
use super::*;
use std::io::{Cursor, Read};

fn xml(file: &File) -> String {
    let mut zip = zip::ZipArchive::new(Cursor::new(file.to_bytes().unwrap())).unwrap();
    let mut text = String::new();
    let name = zip
        .file_names()
        .flatten()
        .find(|n| n.ends_with("/charts/chart1.xml"))
        .unwrap()
        .into_owned();
    zip.by_name(&name)
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

#[test]
fn targets_follow_the_categories_without_becoming_data() {
    for (format, root, child) in [
        (FileFormat::Xlsx, "/Sheet1", None),
        (FileFormat::Xlsb, "/Sheet1", None),
        (
            FileFormat::Pptx,
            "/slide[1]",
            Some(("/", "slide", "layout")),
        ),
        (
            FileFormat::Docx,
            "/body/p[1]",
            Some(("/body", "paragraph", "text")),
        ),
    ] {
        let mut blank = create(format).unwrap();
        if let Some((parent, kind, key)) = child {
            blank = blank
                .add(parent, NewNode::wire(kind).prop(Key::wire(key), "Blank"))
                .unwrap()
                .file;
        }
        for kind in ["column", "line", "area"] {
            let chart = NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("categories"), "A,B,C")
                .prop(Key::wire("data"), "Sales:1,4,2;Plan:3,3,3")
                .prop(Key::wire("referenceLine"), "5:FF0000:Target:dash");
            let added = blank
                .add(root, chart)
                .unwrap_or_else(|e| panic!("{format:?} {kind}: {e}"));
            let path = added.path.to_string();
            let bytes = added.file.to_bytes().unwrap();
            let file = open_bytes(bytes.clone()).unwrap();
            let chart = file.get(path.as_str()).unwrap();
            let prop = chart
                .view()
                .format()
                .unwrap()
                .find(|p| p.key() == "referenceline")
                .unwrap();
            assert_eq!(prop.value().to_string(), "5:FF0000:Target:dash");
            assert_eq!(file.query("series").unwrap().count(), 2);
            assert_eq!(file.query("chart[referenceline]").unwrap().count(), 1);
            assert_eq!(xml(&file).matches("<c:v>5</c:v>").count(), 3);
            let reset = set(&path, &[("targetline", "5:Target:FF0000:dash")]);
            let adjust = set(&path, &[("refline", "-2:#11223380:Cost & Tax:solid")]);
            assert!(file.apply(&reset).unwrap().file().to_bytes().unwrap() == bytes);
            let changed = file.apply(&adjust).unwrap();
            let part = xml(changed.file());
            assert!(part.contains("Cost &amp; Tax") && part.contains("112233"));
            assert!(!changed.file().apply(&adjust).unwrap().value().changed);
            assert!(
                changed
                    .patch()
                    .inverse()
                    .apply(changed.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == bytes
            );
            let grow = set(
                &path,
                &[
                    ("categories", "A,B,C,D"),
                    ("data", "Sales:1,4,2,6;Plan:3,3,3,3"),
                ],
            );
            let grown = file.apply(&grow).unwrap();
            assert_eq!(xml(grown.file()).matches("<c:v>5</c:v>").count(), 4);
            let removed = file.apply(set(&path, &[("refline", "none")])).unwrap();
            assert!(!xml(removed.file()).contains("Target"));
            assert_eq!(removed.file().query("series").unwrap().count(), 2);
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let restored = file.batch([&adjust, &reset], mode).unwrap();
                assert_eq!(xml(restored.file()), xml(&file));
                if child.is_none() {
                    let dump = file.dump().unwrap();
                    assert!(
                        dump.warnings().is_empty(),
                        "{format:?} {kind} {:?}",
                        dump.warnings()
                    );
                    assert_eq!(
                        xml(blank.batch(dump.items(), mode).unwrap().file()),
                        xml(&file)
                    );
                }
            }
        }
    }
}

#[test]
fn duplicate_or_unavailable_lines_name_the_assignment() {
    let blank = create(FileFormat::Xlsx).unwrap();
    let base = NewNode::wire("chart").prop(Key::wire("data"), "Plan:1,2,3");
    for fields in [
        [("chartType", "pie"), ("TargetLine", "2")],
        [("TargetLine", "2"), ("chartType", "pie")],
    ] {
        let err = blank
            .add(
                "/Sheet1",
                base.clone().with_props(Props::from_wire(fields)).unwrap(),
            )
            .unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::UnsupportedProperty, Some("TargetLine"))
        );
    }
    let file = blank.add("/Sheet1", base).unwrap().file;
    for bad in [
        "NaN",
        "eight",
        "0:FF0000:test:unknown",
        "4:00ABCD:t:dash:extra",
    ] {
        let err = file
            .apply(set("/Sheet1/chart[1]", &[("RefLine", bad)]))
            .unwrap_err();
        assert_eq!(
            (err.code(), err.property_wire()),
            (Code::InvalidValue, Some("RefLine"))
        );
    }
    assert!(
        file.apply(set(
            "/Sheet1/chart[1]",
            &[("targetline", "3"), ("RefLine", "2")]
        ))
        .is_err()
    );
}

#[test]
fn a_warning_skips_the_alias_and_still_changes_the_title() {
    use litchi_ops::ItemResult;
    use litchi_ops::batch::{Options, Unsupported};
    let blank = create(FileFormat::Xlsx).unwrap();
    let path = "/Sheet1/chart[1]";
    let key = "TargetLine";
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (kind, data) in [("pie", "A:1,2,3"), ("column", "A:1")] {
        let chart = NewNode::wire("chart")
            .prop(Key::wire("chartType"), kind)
            .prop(Key::wire("data"), data);
        let file = blank.add("/Sheet1", chart).unwrap().file;
        let command = set(path, &[(key, "2"), ("title", "Updated")]);
        let one = file.apply_with(&command, &warn).unwrap();
        assert_eq!(one.value().warnings[0].property_wire(), Some(key));
        check(one.file(), path, &[("title", "Updated")]);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch_with([&command], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(applied) = &batch.value()[0] else {
                panic!("title change missing from {kind}")
            };
            assert_eq!(applied.warnings[0].property_wire(), Some(key));
            assert_eq!(xml(batch.file()), xml(one.file()));
        }
    }
}

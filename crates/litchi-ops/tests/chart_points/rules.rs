//! Threshold fills and subsequent chart edits.
use super::{reference::xml, *};

#[test]
fn bar_rules_follow_both_series_and_keep_the_reference_line() {
    for (format, parent, child) in [
        (
            FileFormat::Docx,
            "/body/p[1]",
            Some(("/body", "paragraph", "text")),
        ),
        (
            FileFormat::Pptx,
            "/slide[1]",
            Some(("/", "slide", "layout")),
        ),
        (FileFormat::Xlsx, "/Sheet1", None),
        (FileFormat::Xlsb, "/Sheet1", None),
    ] {
        let mut page = create(format).unwrap();
        if let Some((root, child, key)) = child {
            page = page
                .add(root, NewNode::wire(child).prop(Key::wire(key), "Blank"))
                .unwrap()
                .file;
        }
        for kind in ["column", "bar"] {
            let mut chart = NewNode::wire("chart")
                .prop(Key::wire("chartType"), kind)
                .prop(Key::wire("categories"), "A,B,C")
                .prop(Key::wire("data"), "Actual:-1,0,4;Budget:2,3,-2")
                .prop(Key::wire("colorRule"), "0:#FF000080:8000BB00");
            if kind == "column" {
                chart = chart.prop(Key::wire("refline"), "3:0000FF:Goal");
            }
            let added = page.add(parent, chart).unwrap();
            let path = added.path.to_string();
            let bytes = added.file.to_bytes().unwrap();
            let file = open_bytes(bytes.clone()).unwrap();
            let source = xml(&file);
            assert_eq!(source.matches("val=\"FF0000\"").count(), 2);
            assert_eq!(source.matches("val=\"00BB00\"").count(), 4);
            check(
                &file,
                &path,
                &[("point1.color", "80FF0000"), ("point2.color", "8000BB00")],
            );
            let rule = set(&path, &[("conditionalcolor", "0:80FF0000:8000BB00")]);
            assert!(file.apply(&rule).unwrap().file().to_bytes().unwrap() == bytes);
            let other = set(&path, &[("colorRule", "2:223344:334455")]);
            let changed = file.apply(&other).unwrap();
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
            let update = set(&path, &[("series1.values", "2,-1,3")]);
            let moved = file.apply(update).unwrap();
            check(
                moved.file(),
                &path,
                &[("point1.color", "8000BB00"), ("point2.color", "80FF0000")],
            );
            let dump = file.dump().unwrap();
            assert!(
                dump.items()
                    .iter()
                    .any(|i| i.kind.as_deref() == Some("chart")),
                "{format:?} {kind} {dump:?}"
            );
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let rebuilt = create(format).unwrap().batch(dump.items(), mode).unwrap();
                assert_eq!(xml(rebuilt.file()), source, "{format:?} {kind} {dump:?}");
                let restored = file.batch([&other, &rule], mode).unwrap();
                assert_eq!(xml(restored.file()), source);
            }
        }
    }
}

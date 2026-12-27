use super::{BatchMode, blank, import, modify, paragraph, replay};
use serde_json::json;

#[test]
fn numeric_order_survives_json_sorting() {
    let items = import(json!({"block/2":paragraph("second"), "block/1":paragraph("first")}));
    let mut items = items;
    let entries = items[1].props.take().unwrap();
    items[1].props = Some(
        ["block/2", "block/1"]
            .into_iter()
            .map(|k| {
                let key = litchi_ops::Key::wire(k);
                (key.clone(), entries.get(key).unwrap().clone())
            })
            .collect(),
    );
    let result = blank().batch(items, BatchMode::Atomic).unwrap();
    assert_eq!(result.file().text().unwrap(), "first\nsecond");
    let same = import(json!({"block/01":paragraph("one"), "block/1":paragraph("two")}));
    assert!(blank().batch(same, BatchMode::Atomic).is_err());
}

#[test]
fn skipped_empty_table_does_not_shift_later_blocks() {
    let table = "<w:tbl><w:tblPr/><w:tblGrid/></w:tbl>";
    let mark = r#"<w:p><w:bookmarkStart w:id="1" w:name="Here"/><w:r><w:t>Book</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#;
    for tail in ["", "<w:p><w:r><w:t>After</w:t></w:r></w:p>"] {
        let file = modify(&blank(), "word/document.xml", |s| {
            s.replace("<w:body>", &format!("<w:body>{table}{mark}{tail}"))
        });
        let copy = replay(&file);
        assert_eq!(
            copy.text().unwrap(),
            if tail.is_empty() {
                "Book"
            } else {
                "Book\nAfter"
            }
        );
    }
}

/// Every item of a group of insertions counts, not only the first one.
#[test]
fn grouped_short_names_refuse_a_later_import_as_single_ones_do() {
    for (kinds, works) in [
        (["paragraph", "paragraph"], true),
        (["p", "paragraph"], false),
        (["paragraph", "p"], false),
    ] {
        // The dump header, the additions, then the import.
        let mut items = import(json!({"block/1":paragraph("Start")}));
        let stories = items.pop().unwrap();
        for (at, kind) in ["paragraph"].iter().chain(&kinds).enumerate() {
            let mut add = litchi_ops::BatchItem::new("add");
            add.parent = Some("/body".into());
            add.kind = Some((*kind).into());
            // Consecutive insertions before a place are published together.
            add.before = (at != 0).then(|| "/body/p[1]".into());
            add.props = Some(litchi_ops::Props::new().with(litchi_ops::Key::wire("text"), "Line"));
            items.push(add);
        }
        items.push(stories);
        let done = blank().batch(items, BatchMode::Atomic);
        assert_eq!(done.is_ok(), works, "{kinds:?}: {:?}", done.err());
    }
}

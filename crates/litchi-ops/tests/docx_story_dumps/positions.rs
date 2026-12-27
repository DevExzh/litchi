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

const MATH: &str = r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>y</m:t></m:r></m:oMath>"#;

fn warns_of_math(file: &litchi_ops::File) -> bool {
    let dump = file.dump().unwrap();
    dump.warnings()
        .iter()
        .any(|w| w.message().contains("inline math"))
}

/// The header is one more operation than a dump may have, unless plain runs
/// join their paragraphs.
#[test]
fn inline_math_leaves_room_for_headers_at_the_operation_limit() {
    use litchi_ops::{Key, NewNode};
    let header = blank()
        .add(
            "/",
            NewNode::wire("header").prop(Key::wire("text"), "On top"),
        )
        .unwrap()
        .file;
    let line = "<w:p><w:r><w:t>Line</w:t></w:r></w:p>";
    let math = format!("<w:p><w:r><w:t>Before</w:t></w:r>{MATH}</w:p>");
    let file = modify(&header, "word/document.xml", |s| {
        s.replace("<w:body>", &format!("<w:body>{}{math}", line.repeat(4_999)))
    });
    assert!(warns_of_math(&file));
    let copy = replay(&file);
    assert_eq!(copy.text().unwrap(), file.text().unwrap());
    assert_eq!(
        super::parts(&copy, "word/header"),
        super::parts(&file, "word/header")
    );
}

#[test]
fn math_that_travels_with_a_bookmark_gives_no_warning() {
    let mark = format!(
        r#"<w:p><w:bookmarkStart w:id="1" w:name="Here"/><w:r><w:t>Book</w:t></w:r><w:bookmarkEnd w:id="1"/>{MATH}</w:p>"#
    );
    let file = modify(&blank(), "word/document.xml", |s| {
        s.replace("<w:body>", &format!("<w:body>{mark}"))
    });
    let copy = replay(&file);
    let kept = String::from_utf8(super::parts(&copy, "word/document.xml").remove(0))
        .unwrap()
        .contains("oMath");
    assert!(kept);
    assert!(!warns_of_math(&file));
    let both = modify(&file, "word/document.xml", |s| {
        s.replace("<w:body>", &format!("<w:body><w:p>{MATH}</w:p>"))
    });
    assert!(warns_of_math(&both));
}

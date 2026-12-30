//! Structural edits in a presentation preserve the surrounding source XML.
use super::{FLAT, presentations, xml};
use litchi_ops::{BatchItem, BatchMode, File, ItemResult, Key, NewNode, Placement};

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .unwrap()
        .into_owned()
}

fn exercise(file: &File, items: &[BatchItem<'_>]) -> File {
    let mut single = file.clone();
    for item in items {
        let change = single
            .apply(item)
            .unwrap_or_else(|e| panic!("{} {e}", item.command));
        assert_eq!(
            change
                .patch()
                .inverse()
                .apply(change.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            single.to_bytes().unwrap()
        );
        single = change.into_parts().0;
    }
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let batch = file.batch(items, mode).unwrap();
        assert!(
            batch
                .value()
                .iter()
                .all(|i| matches!(i, ItemResult::Applied(_)))
        );
        assert_eq!(xml(batch.file()), xml(&single));
        assert_eq!(
            batch
                .patch()
                .inverse()
                .apply(batch.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
    litchi_ops::open_bytes(single.to_bytes().unwrap()).unwrap()
}

#[test]
fn nested_list_insertions_use_the_requested_gap_without_restarting_numbering() {
    let file = litchi_ops::open_bytes(
        include_bytes!("../../../../test-data/odf/corpus/impress-basic.odp").to_vec(),
    )
    .unwrap();
    let shape = "/slide[1]/shape[2]";
    for (place, ordinal) in [
        (
            Placement::after("/slide[1]/shape[2]/paragraph[1]").unwrap(),
            2,
        ),
        (
            Placement::after("/slide[1]/shape[2]/paragraph[2]").unwrap(),
            3,
        ),
        (
            Placement::before("/slide[1]/shape[2]/paragraph[3]").unwrap(),
            3,
        ),
        (
            Placement::before("/slide[1]/shape[2]/paragraph[5]").unwrap(),
            5,
        ),
    ] {
        let edit = file
            .add(
                shape,
                NewNode::wire("paragraph")
                    .at(place)
                    .prop(Key::wire("text"), "Added"),
            )
            .unwrap();
        assert_eq!(
            text(&edit.file, &format!("{shape}/paragraph[{ordinal}]")),
            "Added"
        );
        assert_eq!(xml(&edit.file).matches("text:start-value").count(), 1);
    }
}

#[test]
fn move_swap_and_copy_preserve_list_slots_and_inline_markup() {
    let link = r#"<text:a xlink:href="https://example.org">C</text:a>"#;
    let field = "<text:page-number>1</text:page-number>";
    let body = format!(
        r#"<text:list><text:list-item text:start-value="7"><text:p xml:id="one">A<text:span>B</text:span>{link}D{field}</text:p></text:list-item><text:list-item><text:p>E</text:p></text:list-item></text:list>"#
    );
    let source = FLAT.replace("<text:p>Title</text:p>", &body);
    let shape = "/slide[1]/shape[1]";
    let p = "/slide[1]/shape[1]/paragraph[1]";
    let r = |n| format!("{p}/run[{n}]").into();
    let mut mv = BatchItem::new("move");
    mv.path = Some(r(2));
    mv.after = Some(r(4));
    let mut swap = BatchItem::new("swap");
    swap.path = Some(r(2));
    swap.path2 = Some(r(5));
    let mut copy = BatchItem::new("add");
    copy.parent = Some(p.into());
    copy.from = Some(r(5));
    copy.before = Some(r(1));
    let mut remove = BatchItem::new("remove");
    remove.path = Some(r(4));
    let mut para = BatchItem::new("add");
    para.parent = Some(shape.into());
    para.from = Some(p.into());
    let mut exchange = BatchItem::new("swap");
    exchange.path = Some(p.into());
    exchange.path2 = Some("/slide[1]/shape[1]/paragraph[2]".into());
    for file in presentations(&source) {
        let after = exercise(
            &file,
            &[
                mv.clone(),
                swap.clone(),
                copy.clone(),
                remove.clone(),
                para.clone(),
                exchange.clone(),
            ],
        );
        assert_eq!(text(&after, shape), "E\nCA1BC\nCA1BC");
        let result = xml(&after);
        assert_eq!(result.matches(link).count(), 4);
        assert_eq!(result.matches(field).count(), 2);
        assert_eq!(result.matches("text:start-value").count(), 1);
        assert_eq!(result.matches("xml:id=\"one\"").count(), 1);
    }
}

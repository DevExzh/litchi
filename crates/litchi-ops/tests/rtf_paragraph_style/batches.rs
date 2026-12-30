use super::value;
use litchi_ops::{BatchItem, BatchMode, ItemResult, Key, Props, open_bytes};

fn set(position: usize, key: &'static str, v: &'static str) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(format!("/body/p[{position}]").into());
    item.props = Some(Props::new().with(Key::wire(key), v));
    item
}

#[test]
fn mixed_appearance_sets_share_one_reversible_edit() {
    let source=br"{\rtf1{\colortbl;\red255;\red255;}{\stylesheet{\s1\qc Title;}{\s2\b Body;}}\pard\cbpat2 A\par B\par C\par D\par E\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let change = file
        .batch(
            [
                set(1, "fill", "FF0000"),
                set(2, "styleName", "Title"),
                set(3, "fill", "112233"),
                set(4, "style", "2"),
                set(5, "fill", "334455"),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    assert_eq!(change.diagnostics().commits(), 1);
    for (i, (key, expected)) in [
        ("fill", "#FF0000"),
        ("style", "Title"),
        ("fill", "#112233"),
        ("style", "Body"),
        ("fill", "#334455"),
    ]
    .into_iter()
    .enumerate()
    {
        assert_eq!(
            value(change.file(), &format!("/body/p[{}]", i + 1), key),
            expected
        );
        assert!(matches!(&change.value()[i],ItemResult::Applied(a) if a.changed==(i!=0)));
    }
    let undo = change.patch().inverse().apply(change.file()).unwrap();
    assert_eq!(undo.to_bytes().unwrap(), source);
    let redo = change.patch().apply(&undo).unwrap();
    assert_eq!(redo.to_bytes().unwrap(), change.file().to_bytes().unwrap());
}

#[test]
fn an_unwritable_style_fails_at_its_own_item() {
    let source =
        br"{\rtf1{\stylesheet{\s1 Good;}{\s2\charscalex80 Bad;}}\pard A\par B\par C\par D\par E\par}";
    let file = open_bytes(source.as_slice()).unwrap();
    let items = || {
        [
            set(1, "fill", "135790"),
            set(2, "style", "Good"),
            set(3, "fill", "135790"),
            set(4, "style", "Bad"),
            set(5, "style", "Good"),
        ]
    };
    let err = file.batch(items(), BatchMode::Atomic).unwrap_err();
    assert_eq!(err.item(), Some(3));
    assert_eq!(file.to_bytes().unwrap(), source);
    let best = file.batch(items(), BatchMode::BestEffort).unwrap();
    assert!(matches!(&best.value()[3],ItemResult::Failed(e) if e.item()==Some(3)));
    assert_eq!(value(best.file(), "/body/p[5]", "style"), "Good");
}

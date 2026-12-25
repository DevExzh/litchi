//! Many slides in one batch, with and without a dump's `meta` item.
use super::{BatchItem, BatchMode, Code, previews};
use litchi_ops::{Key, Props, batch::ItemResult};

fn slide(title: String) -> BatchItem<'static> {
    let mut item = BatchItem::new("add");
    item.kind = Some("slide".into());
    item.parent = Some("/".into());
    item.props = Some(
        Props::new()
            .with(Key::wire("title"), title)
            .with(Key::wire("text"), "Body\nline"),
    );
    item
}

fn slides(count: usize) -> Vec<BatchItem<'static>> {
    (0..count).map(|i| slide(format!("Title {i}"))).collect()
}

#[test]
fn a_thousand_slides_fit_in_one_batch() {
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    let meta = source.dump().unwrap().into_items();
    let expected = (0..1000).map(|i| format!("Title {i}")).collect::<Vec<_>>();
    for head in [Vec::new(), meta] {
        let skipped = head.len();
        let items = [head, slides(1000)].concat();
        let change = source.batch(&items, BatchMode::Atomic).unwrap();
        assert_eq!(previews(change.file()), expected);
        let ItemResult::Applied(last) = change.value().last().unwrap() else {
            panic!("the last slide is missing");
        };
        assert_eq!(last.path.as_ref().unwrap().to_string(), "/slide[1000]");
        assert_eq!(change.value().len(), 1000 + skipped);
        let undone = change.patch().inverse().apply(change.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), source.to_bytes().unwrap());
    }
}

#[test]
fn a_refused_slide_among_many_is_named_and_costs_only_itself() {
    let source = litchi_ops::create(litchi_core::FileFormat::Ppt).unwrap();
    for (key, value, code) in [
        ("layout", "999", Code::InvalidValue),
        ("layout", "bigObject", Code::UnsupportedProperty),
        ("text", "a\0b", Code::InvalidValue),
    ] {
        for bad in [0, 1, 299, 599] {
            let mut items = slides(600);
            items[bad].props = Some(
                Props::new()
                    .with(Key::wire("title"), "Refused")
                    .with(Key::wire(key), value),
            );
            let error = source.batch(&items, BatchMode::Atomic).unwrap_err();
            assert_eq!((error.code(), error.item()), (code, Some(bad)));
            let partial = source.batch(&items, BatchMode::BestEffort).unwrap();
            for (i, result) in partial.value().iter().enumerate() {
                assert_eq!(matches!(result, ItemResult::Failed(_)), i == bad, "{i}");
            }
            let titles = previews(partial.file());
            assert_eq!(titles.len(), 599);
            assert_eq!(
                titles.last().unwrap(),
                &format!("Title {}", if bad == 599 { 598 } else { 599 })
            );
        }
    }
}

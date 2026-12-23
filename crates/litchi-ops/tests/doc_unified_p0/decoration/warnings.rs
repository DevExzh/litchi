use super::{BatchItem, BatchMode, ParagraphFormatting, Props, SECOND, layout_doc, prop};
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{Code, ItemResult, open_bytes};

fn set<'a>(path: &'a str, props: Props<'a>) -> BatchItem<'a> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(props);
    item
}

#[test]
fn warning_drops_only_the_refused_spelling() {
    let file = layout_doc(1, ParagraphFormatting::default());
    let warn = Options::new().unsupported(Unsupported::Warn);
    for (first, refused) in [
        (None, ("PbDr.ToP", "inset;4")),
        (None, ("border.right", "outset;4;FF0000")),
        (None, ("ShD", "accent1")),
        (None, ("SHADING.Fill", "accent1")),
        (None, ("pbdr.left", "single;4;accent1")),
        (None, ("shading.val", "nil")),
        (None, ("shd", "nil;FFFFFF")),
        (Some(("pbdr.top", "thin")), ("Border.Top", "thin")),
        (Some(("border.top", "thin")), ("PBdr.Top", "double")),
        (Some(("shd", "FFFFFF")), ("Shading.Fill", "AABBCC")),
        (Some(("shading.fill", "AABBCC")), ("SHD", "FFFFFF")),
    ] {
        let kept = Props::from_wire([("align", "center")].into_iter().chain(first));
        let item = set(
            SECOND,
            kept.clone()
                .with(litchi_ops::Key::wire(refused.0), refused.1),
        );
        let err = file.apply(&item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty, "{refused:?} {err}");
        assert_eq!(err.property_wire(), Some(refused.0));
        let expected = file.set(SECOND, kept).unwrap().to_bytes().unwrap();
        let check = |warnings: &[litchi_ops::Error]| {
            assert_eq!(warnings.len(), 1);
            assert_eq!(warnings[0].code(), Code::UnsupportedProperty);
            assert_eq!(warnings[0].property_wire(), Some(refused.0));
        };
        let single = file.apply_with(&item, &warn).unwrap();
        check(&single.value().warnings);
        assert_eq!(single.file().to_bytes().unwrap(), expected);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let result = file.batch_with([&item], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(applied) = &result.value()[0] else {
                panic!("{refused:?}");
            };
            check(&applied.warnings);
            assert_eq!(result.file().to_bytes().unwrap(), expected);
        }
    }
}

#[test]
fn malformed_values_still_fail_the_item_in_warning_mode() {
    let file = layout_doc(1, ParagraphFormatting::default());
    let warn = Options::new().unsupported(Unsupported::Warn);
    for invalid in [
        ("shd", "foo;AABBCC"),
        ("shd", "nil"), // A lone token is a fill, not a pattern.
        ("pbdr.top", "garbage"),
        ("pbdr.top", "double;120"),
        ("pbdr.top", "single;1"),
    ] {
        let item = set(SECOND, Props::from_wire([("align", "center"), invalid]));
        let next = set("/body/p[3]", Props::from_wire([("align", "right")]));
        let err = file.apply_with(&item, &warn).unwrap_err();
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(err.property_wire(), Some(invalid.0));
        let items = [&item, &next];
        assert_eq!(
            file.batch_with(items, &warn).unwrap_err().code(),
            Code::InvalidValue
        );
        let result = file
            .batch_with(items, &warn.mode(BatchMode::BestEffort))
            .unwrap();
        let [ItemResult::Failed(err), ItemResult::Applied(_)] = result.value() else {
            panic!("{invalid:?}");
        };
        assert_eq!(err.code(), Code::InvalidValue);
        assert_eq!(
            prop(result.file(), SECOND, "align"),
            prop(&file, SECOND, "align")
        );
        assert_eq!(
            prop(result.file(), "/body/p[3]", "align").as_deref(),
            Some("right")
        );
    }
}

#[test]
fn blocked_paragraph_warns_in_isolation_and_in_a_layout_group() {
    let source = include_bytes!("../../../../../test-data/ole/doc/watermark.doc");
    let file = open_bytes(source.to_vec()).unwrap();
    let warn = Options::new().unsupported(Unsupported::Warn);
    for props in [
        Props::from_wire([("bold", "true"), ("ShD", "ABCDEF")]),
        Props::from_wire([("ShD", "ABCDEF")]),
    ] {
        let item = set(SECOND, props);
        let single = file.apply_with(&item, &warn).unwrap();
        assert_eq!(single.value().warnings[0].property_wire(), Some("ShD"));
        assert_eq!(single.file().to_bytes().unwrap(), source);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch_with([&item], &warn.mode(mode)).unwrap();
            let ItemResult::Applied(applied) = &batch.value()[0] else {
                panic!("refused the whole item");
            };
            assert_eq!(applied.warnings[0].property_wire(), Some("ShD"));
            assert_eq!(batch.file().to_bytes().unwrap(), source);
        }
    }
}

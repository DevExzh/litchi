//! Companion properties in atomic and best-effort requests.

use super::kitchen;
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, BatchMode, Code, File, ItemResult, Key, Props};

fn apply(file: &File, item: &BatchItem<'_>, expected: &File, skipped: Option<&str>) {
    let expected = expected.to_bytes().unwrap();
    let options = Options::new().unsupported(Unsupported::Warn);
    let one = file.apply_with(item, &options).unwrap();
    let warnings = &one.value().warnings;
    assert_eq!(warnings.len(), usize::from(skipped.is_some()));
    if let Some(key) = skipped {
        let err = file.apply(item).unwrap_err();
        assert_eq!(err.code(), Code::UnsupportedProperty);
        assert_eq!(err.property_wire(), Some(key));
        assert_eq!(warnings[0].property_wire(), Some(key));
    } else {
        file.apply(item).unwrap();
    }
    assert_eq!(one.file().to_bytes().unwrap(), expected);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file
            .batch_with(
                std::slice::from_ref(item),
                &Options::new().mode(mode).unsupported(Unsupported::Warn),
            )
            .unwrap();
        let ItemResult::Applied(done) = &result.value()[0] else {
            panic!("rejected companion property")
        };
        assert_eq!(done.warnings.len(), warnings.len());
        assert_eq!(result.file().to_bytes().unwrap(), expected);
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(result.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            file.to_bytes().unwrap()
        );
    }
}

#[test]
fn agreeing_and_conflicting_assignments_in_either_order() {
    let file = crate::open_bytes(kitchen()).unwrap();
    let mut add = BatchItem::new("add");
    add.parent = Some("/Data".into());
    add.kind = Some("validation".into());
    let list = Props::new()
        .with(Key::wire("ref"), "H1:H4")
        .with(Key::wire("type"), "list")
        .with(Key::wire("formula1"), "Yes,No");
    add.props = Some(list.clone());
    let with_list = file.apply(&add).unwrap().into_file();
    for (path, first, second, agrees, differs, other) in [
        (
            "/Data/table[1]",
            ("name", "Orders"),
            "DisplayNAME",
            "Orders",
            "Other",
            ("showFirstColumn", "true"),
        ),
        (
            "/Data/col[A]",
            ("width", "20"),
            "autoFit",
            "false",
            "true",
            ("hidden", "true"),
        ),
        (
            "/Data/validation[1]",
            ("inCellDropdown", "false"),
            "ShowDropDown",
            "true",
            "false",
            ("prompt", "Hello"),
        ),
        (
            "",
            ("inCellDropdown", "false"),
            "ShowDropDown",
            "true",
            "false",
            ("prompt", "Hello"),
        ),
    ] {
        let mut item = if path.is_empty() {
            add.clone()
        } else {
            BatchItem::new("set")
        };
        if !path.is_empty() {
            item.path = Some(path.into());
        }
        let base = if path.is_empty() {
            list.clone()
        } else {
            Props::new()
        }
        .with(Key::wire(other.0), other.1);
        let source = if path.ends_with("validation[1]") {
            &with_list
        } else {
            &file
        };
        item.props = Some(base.clone().with(Key::wire(first.0), first.1));
        let expected = source.apply(&item).unwrap().into_file();
        for value in [agrees, differs] {
            for [left, right] in [[first, (second, value)], [(second, value), first]] {
                item.props = Some(
                    base.clone()
                        .with(Key::wire(left.0), left.1)
                        .with(Key::wire(right.0), right.1),
                );
                apply(
                    source,
                    &item,
                    &expected,
                    (value == differs).then_some(second),
                );
            }
        }
    }
}

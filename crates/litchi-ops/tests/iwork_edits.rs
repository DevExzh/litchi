//! Identity and locality of native iWork edits.

#![cfg(all(feature = "keynote", feature = "numbers", feature = "pages"))]

use litchi_ops::{File, PropValue, Props, open_bytes};

fn fixture(name: &str) -> File {
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(name);
    open_bytes(std::fs::read(path).unwrap()).unwrap()
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap()
        .view()
        .format()
        .unwrap()
        .find(|p| p.key() == key)
        .map(|p| p.to_string())
}

fn unchanged(file: &File, path: &str, props: Props<'_>) {
    let commit = file.edit(|tx| tx.set(path, props)).unwrap();
    assert!(commit.patch().is_noop(), "{path}");
    assert!(
        commit.file().to_bytes().unwrap() == file.to_bytes().unwrap(),
        "{path}"
    );
}

#[test]
fn cell_comments_with_one_author_are_independent() {
    for (source, first, second) in [
        (
            "keynote/table-discovery.key",
            "/slide[1]/table[1]/tr[1]/tc[1]",
            "/slide[1]/table[1]/tr[2]/tc[2]",
        ),
        (
            "numbers/basic.numbers",
            "/sheet[1]/table[1]/A1",
            "/sheet[1]/table[1]/B2",
        ),
    ] {
        let mut file = fixture(source);
        for path in [first, second] {
            file = file
                .set(path, Props::from_wire([("comment", "same")]))
                .unwrap();
        }
        for (target, other) in [(first, second), (second, first)] {
            unchanged(&file, target, Props::from_wire([("comment", "same")]));
            let replaced = file
                .set(target, Props::from_wire([("comment", "different")]))
                .unwrap();
            assert_eq!(
                property(&replaced, target, "comment").as_deref(),
                Some("different")
            );
            for start in [&file, &replaced] {
                let clear = start
                    .edit(|tx| tx.set(target, Props::from_wire([("comment", PropValue::Null)])))
                    .unwrap();
                let reopened = open_bytes(clear.file().to_bytes().unwrap()).unwrap();
                assert_eq!(property(&reopened, target, "comment"), None);
                assert_eq!(
                    property(&reopened, other, "comment").as_deref(),
                    Some("same")
                );
                let undo = clear.patch().inverse().apply(&reopened).unwrap();
                assert!(undo.to_bytes().unwrap() == start.to_bytes().unwrap());
            }
        }
    }
}

#[test]
fn displayed_text_keeps_typed_cells_and_formulas() {
    for (source, table, formula) in [
        (
            "keynote/slide-table-read-native.key",
            "/slide[1]/table[1]",
            "/tr[2]/tc[4]",
        ),
        (
            "pages/body-table-cells-native.pages",
            "/body/tbl[1]",
            "/tr[4]/tc[2]",
        ),
    ] {
        let file = fixture(source);
        for suffix in ["/tr[1]/tc[1]", "/tr[2]/tc[2]", "/tr[2]/tc[3]", formula] {
            let path = format!("{table}{suffix}");
            let shown = property(&file, &path, "text").unwrap();
            unchanged(&file, &path, Props::from_wire([("text", &*shown)]));
            let alias = path.replace("/tr[", "/row[").replace("/tc[", "/cell[");
            unchanged(&file, &alias, Props::from_wire([("text", &*shown)]));
        }
        unchanged(
            &file,
            &format!("{table}/tr[2]/tc[2]"),
            Props::from_wire([("value", 12.5)]),
        );
        unchanged(
            &file,
            &format!("{table}/tr[2]/tc[3]"),
            Props::from_wire([("value", true)]),
        );
    }
}

#[test]
fn equal_frame_coordinates_do_not_round_trip_the_other_axes() {
    let file = fixture("keynote/basic.key");
    let path = "/slide[1]/placeholder[1]";
    for key in ["x", "y", "width", "height", "rotation"] {
        let shown = property(&file, path, key).unwrap();
        unchanged(&file, path, Props::from_wire([(key, &*shown)]));
    }
    let x = property(&file, path, "x").unwrap();
    for props in [[("x", &*x), ("y", "40pt")], [("y", "40pt"), ("x", &*x)]] {
        let moved = file.set(path, Props::from_wire(props)).unwrap();
        assert_eq!(property(&moved, path, "y").as_deref(), Some("40pt"));
        assert_eq!(property(&moved, path, "x").unwrap(), x);
    }
}

#[test]
fn numbers_preserves_unchanged_formula_and_cache_together() {
    let file = fixture("numbers/cell-value-native.numbers");
    let path = "/sheet[1]/table[1]/B6";
    let formula = property(&file, path, "formula").unwrap();
    let expression = ("formula", PropValue::from(formula.as_str()));
    let cache = ("cachedValue", PropValue::from(43.5));
    unchanged(&file, path, Props::from_wire([expression.clone()]));
    unchanged(
        &file,
        path,
        Props::from_wire([expression.clone(), cache.clone()]),
    );
    unchanged(&file, path, Props::from_wire([cache, expression]));
    let file = fixture("numbers/custom-datetime-native.numbers");
    let path = "/sheet[1]/table[1]/B2";
    let seconds: f64 = property(&file, path, "value").unwrap().parse().unwrap();
    unchanged(&file, path, Props::from_wire([("value", seconds)]));
}

#[test]
fn repeated_styles_leave_the_package_unchanged() {
    for (name, path, key) in [
        (
            "keynote/basic.key",
            "/slide[1]/placeholder[title]/p[1]/run[1]",
            "bold",
        ),
        ("pages/basic.pages", "/body/p[1]", "font.bold"),
        (
            "numbers/basic.numbers",
            "/sheet[1]/table[1]/B2",
            "font.bold",
        ),
    ] {
        let props = Props::from_wire([(key, true)]);
        let file = fixture(name).set(path, &props).unwrap();
        unchanged(&file, path, props);
    }
}

#[test]
fn a_changed_value_followed_by_the_original_uses_the_staged_cell() {
    for (source, path, key) in [
        (
            "keynote/table-discovery.key",
            "/slide[1]/table[1]/tr[1]/tc[1]",
            "text",
        ),
        ("numbers/basic.numbers", "/sheet[1]/table[1]/B2", "value"),
        (
            "pages/body-table-cells-native.pages",
            "/body/tbl[1]/tr[1]/tc[1]",
            "text",
        ),
    ] {
        let file = fixture(source)
            .set(path, Props::from_wire([(key, "first")]))
            .unwrap();
        let commit = file
            .edit(|tx| {
                tx.set(path, Props::from_wire([(key, "second")]))?;
                tx.set(path, Props::from_wire([(key, "first")]))
            })
            .unwrap();
        assert_eq!(property(commit.file(), path, key).as_deref(), Some("first"));
        for keys in [["text", "value"], ["value", "text"], [key, key]] {
            let result = file.set(
                path,
                Props::from_wire([(keys[0], "first"), (keys[1], "second")]),
            );
            assert_eq!(result.unwrap_err().code(), litchi_ops::Code::InvalidValue);
        }
    }
}

#[test]
fn coalesced_numbers_edits_compare_each_stored_value() {
    use litchi_ops::batch::{BatchItem, BatchMode, ItemResult};

    let set = |cell: &str, value: PropValue<'static>| {
        let mut item = BatchItem::new("set");
        item.path = Some(format!("/sheet[1]/table[1]/{cell}").into());
        item.props = Some(Props::from_wire([("value", value)]));
        item
    };
    let base = fixture("numbers/basic.numbers")
        .batch(
            [set("C4", 7_i64.into()), set("D4", true.into())],
            BatchMode::Atomic,
        )
        .unwrap();
    let edited = base
        .file()
        .batch(
            [
                set("B4", 5_i64.into()),
                set("C4", 7_i64.into()),
                set("D4", true.into()),
            ],
            BatchMode::Atomic,
        )
        .unwrap();
    for (index, result) in edited.value().iter().enumerate() {
        let ItemResult::Applied(item) = result else {
            panic!("{result:?}")
        };
        assert_eq!(item.changed, index == 0, "{index}");
    }
}

#[test]
fn mixed_batches_report_only_the_items_that_changed() {
    use litchi_ops::batch::{BatchItem, BatchMode, ItemResult};

    for (name, path, other, key, same) in [
        (
            "keynote/basic.key",
            "/slide[1]/placeholder[1]",
            "/slide[1]/shape[1]",
            "rotation",
            "0",
        ),
        (
            "pages/basic.pages",
            "/body/p[1]",
            "/body/p[3]",
            "text",
            "2026-08-07",
        ),
    ] {
        let sets = [
            (path, "text", "replacement"),
            (other, key, same),
            (path, "text", "replacement"),
        ];
        let items = sets.map(|(target, key, value)| {
            let mut item = BatchItem::new("set");
            item.path = Some(target.into());
            item.props = Some(Props::from_wire([(key, value)]));
            item
        });
        let result = fixture(name).batch(items, BatchMode::Atomic).unwrap();
        for (index, item) in result.value().iter().enumerate() {
            assert!(
                matches!(item, ItemResult::Applied(a) if a.changed == (index == 0)),
                "{name} {index} {item:?}"
            );
        }
    }
}

#[test]
fn equal_spelling_does_not_hide_a_scalar_type_change() {
    for (name, path) in [
        ("numbers/basic.numbers", "/sheet[1]/table[1]/B3"),
        (
            "pages/body-table-cells-native.pages",
            "/body/tbl[1]/tr[1]/tc[1]",
        ),
        (
            "keynote/table-discovery.key",
            "/slide[1]/table[1]/tr[1]/tc[1]",
        ),
    ] {
        let file = fixture(name);
        for (typed, literal) in [(PropValue::from(42_i64), "42"), (true.into(), "TrUe")] {
            let change = file
                .edit(|tx| {
                    tx.set(path, Props::from_wire([("value", typed)]))?;
                    tx.set(path, Props::from_wire([("value", literal)]))
                })
                .unwrap();
            let edited = change.file();
            assert_eq!(
                property(edited, path, "type").as_deref(),
                Some("text"),
                "{name}"
            );
            assert_eq!(
                edited.get(path).unwrap().view().text().unwrap().as_deref(),
                Some(literal)
            );
            unchanged(edited, path, Props::from_wire([("value", literal)]));
            let undo = change.patch().inverse().apply(edited).unwrap();
            assert!(undo.to_bytes().unwrap() == file.to_bytes().unwrap());
        }
    }
}

#[test]
fn pages_formula_display_and_explicit_value_are_distinct() {
    let file = fixture("pages/body-table-cells-native.pages");
    let path = "/body/tbl[1]/tr[4]/tc[2]";
    unchanged(&file, path, Props::from_wire([("text", "5.5")]));
    let literal = file
        .set(path, Props::from_wire([("value", "5.5")]))
        .unwrap();
    assert_eq!(property(&literal, path, "type").as_deref(), Some("text"));
    assert_eq!(property(&literal, path, "formula"), None);
}

#[test]
fn a_matching_cache_still_requires_the_formula() {
    let file = fixture("numbers/cell-value-native.numbers");
    let path = "/sheet[1]/table[1]/B6";
    let cache = ("cachedValue", PropValue::from(43.5));
    let comment = ("comment", PropValue::from("other"));
    for pair in [[cache.clone(), comment.clone()], [comment, cache]] {
        let err = file.set(path, Props::from_wire(pair)).unwrap_err();
        assert_eq!(err.code(), litchi_ops::Code::InvalidArgument);
        assert_eq!(err.property_wire(), Some("cachedValue"));
    }
}

#[test]
fn only_settable_properties_conflict() {
    for (name, path, unknown) in [
        ("pages/basic.pages", "/body/p[1]", "FoRMuLa"),
        ("keynote/basic.key", "/slide[1]/shape[1]", "VaLuE"),
        (
            "pages/body-table-cells-native.pages",
            "/body/tbl[1]/tr[2]/tc[2]",
            "formula",
        ),
        (
            "keynote/table-discovery.key",
            "/slide[1]/table[1]/tr[2]/tc[2]",
            "formula",
        ),
    ] {
        let file = fixture(name);
        let text = ("text", "Updated");
        let extra = (unknown, "=1");
        for pair in [[text, extra], [extra, text]] {
            let err = file.set(path, Props::from_wire(pair)).unwrap_err();
            assert_eq!(
                err.code(),
                litchi_ops::Code::UnsupportedProperty,
                "{name} {unknown}"
            );
            assert_eq!(err.property_wire(), Some(unknown));
        }
    }
}

#[test]
fn first_reply_survives_a_native_numbers_reopen() {
    use litchi_numbers::{At, Package, SheetSelector, TableSelector};
    let sheet = SheetSelector::index(0);
    let table = TableSelector::index(0);
    let cell = At::new(1, 1);
    let source = include_bytes!("../../../test-data/iwork/numbers/basic.numbers");
    let file = Package::from_bytes(source).unwrap();
    let root = file
        .set_table_cell_comment(sheet, table, cell, "root")
        .unwrap();
    let mut bytes = Vec::new();
    root.package().write_to(&mut bytes).unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    let reply = reopened
        .add_table_cell_comment_reply(sheet, table, cell, "first")
        .unwrap();
    let replies = reply
        .package()
        .table_cell_comment_replies(sheet, table, cell)
        .unwrap();
    assert_eq!(replies[0].text(), "first");
    let next = reply
        .package()
        .add_table_cell_comment_reply(sheet, table, cell, "second")
        .unwrap();
    let replies = next
        .package()
        .table_cell_comment_replies(sheet, table, cell)
        .unwrap();
    assert_eq!(replies[1].text(), "second");
    let undo = reply
        .package()
        .apply_table_cell_comment_reply(&reply.patch().inverse())
        .unwrap();
    let mut restored = Vec::new();
    undo.package().write_to(&mut restored).unwrap();
    assert!(restored == bytes);
}

#[test]
fn removing_an_author_from_a_native_registry_allows_new_comments() {
    let file = fixture("numbers/comment-metadata-native-resaved.numbers");
    let first = "/sheet[1]/table[1]/A1";
    let second = "/sheet[1]/table[1]/B2";
    let start = file
        .set(
            first,
            Props::from_wire([("comment", "Focused source comment")]),
        )
        .unwrap();
    let cleared = start
        .edit(|tx| {
            for cell in [second, first] {
                tx.set(cell, Props::from_wire([("comment", PropValue::Null)]))?;
            }
            Ok(())
        })
        .unwrap();
    let reopened = open_bytes(cleared.file().to_bytes().unwrap()).unwrap();
    assert!(reopened.validate().unwrap().is_valid());
    let edited = reopened
        .set(second, Props::from_wire([("comment", "new root")]))
        .unwrap();
    assert_eq!(
        property(&edited, second, "comment").as_deref(),
        Some("new root")
    );
    let undo = cleared.patch().inverse().apply(&reopened).unwrap();
    assert!(undo.to_bytes().unwrap() == start.to_bytes().unwrap());
}

#[test]
fn validation_finds_a_missing_registered_author() {
    use litchi_iwa_archive::{Limits, SourceCatalog, iwa::SnappyStream, package::EntryEdit};
    let bytes =
        include_bytes!("../../../test-data/iwork/numbers/comment-metadata-native-resaved.numbers");
    let name = "Index/AnnotationAuthorStorage-128.iwa";
    let limits = Limits::default();
    let catalog = SourceCatalog::from_bytes(bytes, limits).unwrap();
    let mut archive = catalog.components().get(name).unwrap().archive().clone();
    // Change only the second author link, leaving the comment's own author intact.
    let data = &mut archive.object_mut(128).unwrap().messages[0].data;
    assert_eq!(&data[5..], &[10, 3, 8, 231, 1]);
    data[8] = 232;
    let payload = archive
        .to_bytes(limits.effective_archive_limits().unwrap())
        .unwrap();
    let compressed = SnappyStream::compress(&payload, limits.snappy_limits().unwrap()).unwrap();
    let broken = catalog
        .package()
        .reassemble_to_bytes(&[EntryEdit::new(name, &compressed)], limits)
        .unwrap();
    let file = open_bytes(broken).unwrap();
    assert!(!file.validate().unwrap().is_valid());
}

#[test]
fn materialized_media_without_a_filename_is_invalid_metadata() {
    use litchi_iwa_archive::{Limits, SourceCatalog, iwa::SnappyStream, package::EntryEdit};
    let bytes = include_bytes!("../../../test-data/iwork/numbers/audio-playback-native.numbers");
    let name = "Index/Metadata.iwa";
    let limits = Limits::default();
    let catalog = SourceCatalog::from_bytes(bytes, limits).unwrap();
    let mut archive = catalog.components().get(name).unwrap().archive().clone();
    let data = &mut archive.object_mut(2).unwrap().messages[0].data;
    // Replace DataInfo.file_name with a bookmark of the same length.
    let field = b"\x22\x0dringin-16.wav";
    let offset = data
        .windows(field.len())
        .position(|bytes| bytes == field)
        .unwrap();
    data[offset] = 0x32;
    let payload = archive
        .to_bytes(limits.effective_archive_limits().unwrap())
        .unwrap();
    let compressed = SnappyStream::compress(&payload, limits.snappy_limits().unwrap()).unwrap();
    let broken = catalog
        .package()
        .reassemble_to_bytes(&[EntryEdit::new(name, &compressed)], limits)
        .unwrap();
    let file = open_bytes(broken).unwrap();
    let report = file.validate().unwrap();
    let issue = report.errors().next().unwrap();
    assert!(issue.message().contains("invalid"));
    assert_eq!(issue.locations()[0].part(), Some(name));
}

#[test]
fn numbers_compares_resolved_types_alongside_a_matching_formula_cache() {
    let at = "/sheet[1]/table[1]/B3";
    let file = fixture("numbers/cell-value-native.numbers")
        .set(at, Props::from_wire([("value", 42.5)]))
        .unwrap();
    let formula = "/sheet[1]/table[1]/B6";
    let cli = ["value=42.5".to_owned()];
    // B2 feeds the formula and cannot be rewritten even with the same number.
    unchanged(
        &file,
        "/sheet[1]/table[1]/B2",
        Props::from_cli(&cli).unwrap(),
    );
    let expression = ("formula", PropValue::from("=(B2+1)"));
    let cache = ("cachedValue", PropValue::from(43.5));
    let value = ("value", PropValue::from(42.5));
    let kind = ("type", PropValue::from("string"));
    for (cell, pair) in [
        (
            [kind.clone(), value.clone()],
            [expression.clone(), cache.clone()],
        ),
        ([value, kind], [cache, expression]),
    ] {
        let set = Props::from_wire(cell);
        let cached = Props::from_wire(pair);
        let edit = file
            .edit(|tx| {
                tx.set(at, &set)?;
                tx.set(formula, &cached)
            })
            .unwrap();
        assert!(edit.diagnostics().changed());
        let text = edit.file();
        assert_eq!(property(text, at, "type").as_deref(), Some("text"));
        unchanged(text, at, set);
        unchanged(text, formula, cached);
        let number = text.set(at, Props::from_cli(&cli).unwrap()).unwrap();
        assert_eq!(property(&number, at, "type").as_deref(), Some("number"));
        unchanged(&number, at, Props::from_cli(&cli).unwrap());
        let undo = edit.patch().inverse().apply(text).unwrap();
        assert!(undo.to_bytes().unwrap() == file.to_bytes().unwrap());
    }
}

#[test]
fn numbers_explicit_number_retypes_date_seconds() {
    let file = fixture("numbers/custom-datetime-native.numbers");
    let path = "/sheet[1]/table[1]/B2";
    let seconds = property(&file, path, "value").unwrap();
    let value = ("value", seconds.as_str());
    let kind = ("type", "number");
    for props in [
        Props::from_wire([kind]),
        Props::from_wire([kind, value]),
        Props::from_wire([value, kind]),
    ] {
        let edit = file.edit(|tx| tx.set(path, &props)).unwrap();
        let next = edit.file();
        assert_eq!(property(next, path, "type").as_deref(), Some("number"));
        assert_eq!(property(next, path, "value").as_ref(), Some(&seconds));
        unchanged(next, path, props);
        let undo = edit.patch().inverse().apply(next).unwrap();
        assert!(undo.to_bytes().unwrap() == file.to_bytes().unwrap());
    }
}

#[path = "iwork_edits/comment_references.rs"]
mod comment_references;

#[test]
fn removing_the_last_commented_pages_table_preserves_its_author() {
    for source in [
        "pages/body-table-read-native.pages",
        "pages/body-table-comment-hidden-native-saved.pages",
    ] {
        let file = fixture(source);
        let commit = file.edit(|edit| edit.remove("/body/tbl[1]")).unwrap();
        let reopened = open_bytes(commit.file().to_bytes().unwrap()).unwrap();
        assert!(reopened.validate().unwrap().is_valid(), "{source}");
        assert_eq!(
            reopened.query("tbl").unwrap().count() + 1,
            file.query("tbl").unwrap().count()
        );
        let restored = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

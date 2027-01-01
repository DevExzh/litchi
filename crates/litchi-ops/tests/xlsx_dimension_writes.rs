//! Unified XLSX row and column dimension writes.
#![cfg(feature = "xlsx")]

#[path = "xlsx_dimension_writes/fill.rs"]
mod fill;

use litchi_core::selector::{Path as SelectorPath, Query, Scope};
use litchi_ops::transaction::SemanticLimits;
use litchi_ops::{Code, File, OpenOptions, PropValue, Props, SourceMode, props};

const ROW3: &str = "/sheet[1]/row[3]";
const ROW5: &str = "/sheet[1]/row[5]";
const COL_B: &str = "/sheet[1]/col[B]";
const COL_D: &str = "/sheet[1]/col[D]";

fn fixture() -> Vec<u8> {
    let workbook = litchi_xlsx::Package::new().expect("create native workbook");
    let mut edit = workbook.edit().expect("start native workbook edit");
    let mut sheet = edit
        .sheet("Sheet1")
        .expect("find Sheet1")
        .expect("Sheet1 worksheet");
    sheet.set("A1", "row one").expect("seed row one");
    sheet.set("A3", "row three").expect("seed row three");
    sheet.set("B1", "column B").expect("seed column B");
    sheet
        .column("B")
        .expect("seed explicit column B record")
        .width(10.0)
        .expect("seed column B width");
    edit.commit()
        .expect("commit dimension fixture")
        .into_package()
        .to_bytes()
        .expect("serialize dimension fixture")
}

fn open_owner(bytes: &[u8], eager: bool) -> File {
    let mode = if eager {
        SourceMode::Eager
    } else {
        SourceMode::Auto
    };
    litchi_ops::open_bytes_with(bytes.to_vec(), &OpenOptions::new().source_mode(mode))
        .expect("open XLSX owner")
}

fn format_property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .expect("resolve dimension node")
        .view()
        .format()
        .expect("read dimension properties")
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn root_query(selector: &str) -> Query<'_> {
    Query::parse(selector)
        .expect("parse dimension selector")
        .with_scope(Scope::Path(Box::new(
            SelectorPath::parse("/").expect("root selector scope"),
        )))
}

#[test]
fn implicit_rows_and_columns_accept_typed_dimension_writes_and_survive_reopen() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);
        let original_bytes = original.to_bytes().expect("serialize original");

        // Row 5 and column D have no source records in the fixture. Their
        // addressing paths still select checked logical dimensions and the
        // native editor materializes only the requested records.
        let row = original
            .set(ROW5, props! { litchi_ops::Key::wire("height") => "24pt", litchi_ops::Key::wire("hidden") => true })
            .expect("write an implicit row dimension");
        assert_eq!(
            format_property(&row, ROW5, "height").as_deref(),
            Some("24pt")
        );
        assert_eq!(
            format_property(&row, ROW5, "hidden").as_deref(),
            Some("true")
        );

        let column = row
            .set(COL_D, props! { litchi_ops::Key::wire("width") => 12.5_f64, litchi_ops::Key::wire("hidden") => true })
            .expect("write an implicit column dimension");
        assert_eq!(
            format_property(&column, COL_D, "width").as_deref(),
            Some("12.5")
        );
        assert_eq!(
            format_property(&column, COL_D, "hidden").as_deref(),
            Some("true")
        );

        let published = column.to_bytes().expect("publish dimension edits");
        let reopened = open_owner(&published, eager);
        assert_eq!(
            format_property(&reopened, ROW5, "height").as_deref(),
            Some("24pt")
        );
        assert_eq!(
            format_property(&reopened, ROW5, "hidden").as_deref(),
            Some("true")
        );
        assert_eq!(
            format_property(&reopened, COL_D, "width").as_deref(),
            Some("12.5")
        );
        assert_eq!(
            format_property(&reopened, COL_D, "hidden").as_deref(),
            Some("true")
        );

        let published_again = column
            .set(ROW5, props! { litchi_ops::Key::wire("height") => "24pt", litchi_ops::Key::wire("hidden") => true })
            .expect("repeat the same row dimensions")
            .set(COL_D, props! { litchi_ops::Key::wire("width") => 12.5_f64, litchi_ops::Key::wire("hidden") => true })
            .expect("repeat the same column dimensions")
            .to_bytes()
            .expect("publish repeated dimensions");
        assert_eq!(
            published_again, published,
            "repeating identical dimensions is an exact no-op"
        );
        assert_ne!(
            original_bytes, published,
            "dimension edits must differ from the untouched source"
        );
    }
}

#[test]
fn scoped_dimension_selectors_deduplicate_rows_and_columns() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);
        let rows = root_query("row[3], row[3]");
        let row_matches = original
            .query(rows.clone())
            .expect("run duplicate row selector")
            .collect::<litchi_ops::Result<Vec<_>>>()
            .expect("read duplicate row matches");
        assert_eq!(
            row_matches.len(),
            1,
            "selector unions deduplicate row nodes"
        );
        let row = original
            .set(rows, props! { litchi_ops::Key::wire("height") => "18pt", litchi_ops::Key::wire("hidden") => true })
            .expect("set one deduplicated row target");
        assert_eq!(
            format_property(&row, ROW3, "height").as_deref(),
            Some("18pt")
        );
        assert_eq!(
            format_property(&row, ROW3, "hidden").as_deref(),
            Some("true")
        );

        let columns = root_query("col[B], col[B]");
        let column_matches = row
            .query(columns.clone())
            .expect("run duplicate column selector")
            .collect::<litchi_ops::Result<Vec<_>>>()
            .expect("read duplicate column matches");
        assert_eq!(
            column_matches.len(),
            1,
            "selector unions deduplicate column nodes"
        );
        let column = row
            .set(columns, props! { litchi_ops::Key::wire("width") => 14.0_f64, litchi_ops::Key::wire("hidden") => true })
            .expect("set one deduplicated column target");
        assert_eq!(
            format_property(&column, COL_B, "width").as_deref(),
            Some("14")
        );
        assert_eq!(
            format_property(&column, COL_B, "hidden").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn dimension_transaction_replays_inverses_and_keeps_source_immutable() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);
        let original_bytes = original.to_bytes().expect("serialize original");
        let commit = original
            .edit(|transaction| {
                transaction.set(ROW3, props! { litchi_ops::Key::wire("height") => "22pt", litchi_ops::Key::wire("hidden") => true })?;
                transaction.set(COL_B, props! { litchi_ops::Key::wire("width") => 16.0_f64, litchi_ops::Key::wire("hidden") => true })?;
                Ok::<_, litchi_ops::Error>(())
            })
            .expect("stage row and column dimensions");
        assert!(commit.diagnostics().changed());
        assert_eq!(commit.diagnostics().operations(), 2);
        assert_eq!(
            format_property(commit.file(), ROW3, "height").as_deref(),
            Some("22pt")
        );
        assert_eq!(
            format_property(commit.file(), COL_B, "width").as_deref(),
            Some("16")
        );

        let replayed = commit
            .patch()
            .apply(&original)
            .expect("replay dimension patch");
        assert_eq!(
            replayed.to_bytes().expect("serialize replay"),
            commit.file().to_bytes().expect("serialize target")
        );
        let restored = commit
            .patch()
            .inverse()
            .apply(commit.file())
            .expect("inverse dimension patch");
        assert_eq!(
            restored.to_bytes().expect("serialize inverse"),
            original_bytes
        );
        assert_eq!(
            original.to_bytes().expect("serialize unchanged source"),
            original_bytes
        );
    }
}

#[test]
fn dimension_target_limits_and_mixed_families_refuse_atomically() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);
        let original_bytes = original.to_bytes().expect("serialize original");

        let limits = SemanticLimits::builder()
            .max_expanded_targets(1)
            .expect("expanded target limit")
            .build()
            .expect("valid semantic limits");
        let too_many = original
            .edit_with_options(
                litchi_ops::EditOptions::new().semantic_limits(limits),
                |transaction| {
                    transaction.set(
                        root_query("row[1], row[3]"),
                        props! { litchi_ops::Key::wire("height") => "20pt" },
                    )?;
                    Ok::<_, litchi_ops::Error>(())
                },
            )
            .expect_err("two row targets exceed the configured bound");
        assert_eq!(too_many.code(), Code::LimitExceeded);
        assert_eq!(
            original.to_bytes().expect("serialize after target refusal"),
            original_bytes
        );

        let mixed = original
            .set(
                root_query("row[1], cell"),
                Props::new().with(litchi_ops::Key::wire("height"), "20pt"),
            )
            .expect_err("row and cell targets cannot share a dimension write");
        assert_eq!(mixed.code(), Code::UnsupportedElement);
        assert_eq!(
            original.to_bytes().expect("serialize after mixed refusal"),
            original_bytes
        );
    }
}

#[test]
fn dimension_outline_aliases_and_collapsed_round_trip_for_rows_and_columns() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);

        for (alias, level) in [
            ("outline", 2_i32),
            ("group", 3_i32),
            ("outlineLevel", 4_i32),
        ] {
            let row = original
                .set(
                    ROW3,
                    Props::new()
                        .with(litchi_ops::Key::wire(alias), level)
                        .with(litchi_ops::Key::wire("collapsed"), true),
                )
                .expect("row outline aliases are accepted");
            assert_eq!(
                format_property(&row, ROW3, "outlineLevel"),
                Some(level.to_string())
            );
            assert_eq!(
                format_property(&row, ROW3, "collapsed").as_deref(),
                Some("true")
            );

            let column = original
                .set(
                    COL_B,
                    Props::new()
                        .with(litchi_ops::Key::wire(alias), level)
                        .with(litchi_ops::Key::wire("collapsed"), true),
                )
                .expect("column outline aliases are accepted");
            assert_eq!(
                format_property(&column, COL_B, "outlineLevel"),
                Some(level.to_string())
            );
            assert_eq!(
                format_property(&column, COL_B, "collapsed").as_deref(),
                Some("true")
            );
        }
    }
}

#[test]
fn null_resets_all_row_and_column_dimension_properties() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);
        let configured = original
            .set(
                ROW3,
                props! {
                    litchi_ops::Key::wire("height") => "22pt",
                    litchi_ops::Key::wire("hidden") => true,
                    litchi_ops::Key::wire("outline") => 2,
                    litchi_ops::Key::wire("collapsed") => true,
                },
            )
            .expect("configure row dimensions")
            .set(
                COL_B,
                props! {
                    litchi_ops::Key::wire("width") => 18.0_f64,
                    litchi_ops::Key::wire("hidden") => true,
                    litchi_ops::Key::wire("group") => 3,
                    litchi_ops::Key::wire("collapsed") => true,
                },
            )
            .expect("configure column dimensions");

        let reset = configured
            .set(
                ROW3,
                Props::new()
                    .with(litchi_ops::Key::wire("height"), PropValue::Null)
                    .with(litchi_ops::Key::wire("hidden"), PropValue::Null)
                    .with(litchi_ops::Key::wire("outlineLevel"), PropValue::Null)
                    .with(litchi_ops::Key::wire("collapsed"), PropValue::Null),
            )
            .expect("reset row dimensions")
            .set(
                COL_B,
                Props::new()
                    .with(litchi_ops::Key::wire("width"), PropValue::Null)
                    .with(litchi_ops::Key::wire("hidden"), PropValue::Null)
                    .with(litchi_ops::Key::wire("outline"), PropValue::Null)
                    .with(litchi_ops::Key::wire("collapsed"), PropValue::Null),
            )
            .expect("reset column dimensions");

        for key in ["height", "hidden", "outlineLevel", "collapsed"] {
            assert_eq!(format_property(&reset, ROW3, key), None, "row {key} reset");
        }
        for key in ["width", "hidden", "outlineLevel", "collapsed"] {
            assert_eq!(
                format_property(&reset, COL_B, key),
                None,
                "column {key} reset"
            );
        }
    }
}

#[test]
fn duplicate_dimension_aliases_are_invalid_arguments() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);
        let row_error = original
            .set(
                ROW3,
                Props::new()
                    .with(litchi_ops::Key::wire("outline"), 1)
                    .with(litchi_ops::Key::wire("outlineLevel"), 2),
            )
            .expect_err("duplicate row outline aliases");
        assert_eq!(row_error.code(), Code::InvalidArgument);

        let column_error = original
            .set(
                COL_B,
                Props::new()
                    .with(litchi_ops::Key::wire("group"), 1)
                    .with(litchi_ops::Key::wire("outline"), 2),
            )
            .expect_err("duplicate column outline aliases");
        assert_eq!(column_error.code(), Code::InvalidArgument);
    }
}

#[test]
fn dimension_values_outside_native_domains_are_invalid() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);
        let original_bytes = original.to_bytes().expect("serialize original");

        for (path, properties, property) in [
            (
                ROW3,
                Props::new().with(litchi_ops::Key::wire("height"), "410pt"),
                "height",
            ),
            (
                COL_B,
                Props::new().with(litchi_ops::Key::wire("width"), 256.0_f64),
                "width",
            ),
            (
                ROW3,
                Props::new().with(litchi_ops::Key::wire("outline"), 8_i32),
                "outline",
            ),
        ] {
            let error = original
                .set(path, properties)
                .expect_err("out-of-domain dimension value");
            assert_eq!(error.code(), Code::InvalidValue, "{property}");
            assert_eq!(error.property_wire(), Some(property), "{property}");
            assert_eq!(
                original.to_bytes().expect("serialize after invalid value"),
                original_bytes,
                "invalid {property} must not publish a partial write"
            );
        }
    }
}

#[test]
fn dimension_staged_byte_limit_and_unknown_predicate_refuse_atomically() {
    let bytes = fixture();
    for eager in [false, true] {
        let original = open_owner(&bytes, eager);
        let original_bytes = original.to_bytes().expect("serialize original");
        let staged_limits = SemanticLimits::builder()
            .max_staged_bytes(64)
            .expect("staged limit")
            .build()
            .expect("valid staged limit");
        let staged = original
            .edit_with_options(
                litchi_ops::EditOptions::new().semantic_limits(staged_limits),
                |transaction| {
                    transaction.set(ROW3, props! { litchi_ops::Key::wire("height") => "20pt" })?;
                    Ok::<_, litchi_ops::Error>(())
                },
            )
            .expect_err("dimension payload must exceed a 64-byte staged budget");
        assert_eq!(staged.code(), Code::LimitExceeded);

        let unknown = original
            .set(
                root_query("row[unknownDimension=true]"),
                props! { litchi_ops::Key::wire("height") => "20pt" },
            )
            .expect_err("unknown dynamic-table dimension predicate is not a match");
        assert_eq!(unknown.code(), Code::NotFound);

        let invalid = original
            .set(
                root_query("row[@unknownDimension=true]"),
                props! { litchi_ops::Key::wire("height") => "20pt" },
            )
            .expect_err("unknown explicit dimension predicate cannot widen a write");
        assert_eq!(invalid.code(), Code::InvalidSelector);
        assert_eq!(
            original.to_bytes().expect("serialize after refusals"),
            original_bytes
        );
    }
}

#[test]
fn autofit_measures_each_column_before_the_edit_and_preserves_cells() {
    use litchi_ops::Key;
    let source = open_owner(&fixture(), false)
        .set(
            "/Sheet1/A1",
            props! {Key::wire("value") => "short\n東京広島京都"},
        )
        .unwrap()
        .set(
            "/Sheet1/B1",
            props! {Key::wire("value") => 0.125, Key::wire("numberformat") => "0.00%"},
        )
        .unwrap()
        .set("/Sheet1/col[A]", props! {Key::wire("width") => 14.0})
        .unwrap()
        .to_bytes()
        .unwrap();
    for file in [open_owner(&source, false), open_owner(&source, true)] {
        let target = root_query("col[A], col[B]");
        let fit = props! {Key::wire("autoFit") => true, Key::wire("hidden") => true};
        let commit = file.edit(|tx| tx.set(target.clone(), fit.clone())).unwrap();
        let saved = commit.file().to_bytes().unwrap();
        let reopened = open_owner(&saved, false);
        for (col, width) in [("A", "14"), ("B", "8")] {
            let path = format!("/Sheet1/col[{col}]");
            assert_eq!(
                format_property(&reopened, &path, "width").as_deref(),
                Some(width)
            );
            assert_eq!(
                format_property(&reopened, &path, "hidden").as_deref(),
                Some("true")
            );
        }
        assert_eq!(
            format_property(&reopened, "/Sheet1/B1", "display").as_deref(),
            Some("12.50%")
        );
        assert_eq!(
            reopened.set(target, fit).unwrap().to_bytes().unwrap(),
            saved
        );
        assert_eq!(
            commit
                .patch()
                .inverse()
                .apply(commit.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            source
        );
        let fixed = reopened
            .set(COL_B, props! {Key::wire("autofit") => false})
            .unwrap()
            .to_bytes()
            .unwrap();
        let native = litchi_xlsx::Package::from_bytes(&fixed).unwrap();
        let sheet = native.workbook_ref().sheet(0usize).unwrap().unwrap();
        assert!(sheet.column("A").unwrap().best_fit());
        assert!(!sheet.column("B").unwrap().best_fit());
        assert_eq!(sheet.column("B").unwrap().width().unwrap().get(), 8.0);
    }
}

#[test]
fn autofit_rejects_ambiguous_widths_and_invalid_flags() {
    use litchi_ops::Key;
    let file = open_owner(&fixture(), false);
    let fit = Key::wire("autofit");
    let width = Key::wire("width");
    for conflict in [
        props! {fit.clone() => true, width.clone() => 10.0},
        props! {width => 10.0, fit.clone() => true},
    ] {
        let error = file.set(COL_B, conflict).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("autofit"));
    }
    assert_eq!(
        file.set(COL_B, props! {fit => true, Key::wire("autoFit") => false})
            .unwrap_err()
            .code(),
        Code::InvalidArgument
    );
    let error = file
        .set(COL_B, props! {Key::wire("AutoFit") => "invalid"})
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(error.property_wire(), Some("AutoFit"));
}

/// The first worksheet with `head` in front of its rows.
fn with_head(head: &str) -> File {
    let bytes = litchi_ops::create(litchi_core::FileFormat::Xlsx)
        .unwrap()
        .to_bytes()
        .unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let part = package.get_part_mut(&uri).unwrap();
    let xml = std::str::from_utf8(part.blob()).unwrap();
    let at = xml.find("<sheetData").unwrap();
    let xml = [&xml[..at], head, &xml[at..]].concat();
    part.set_blob(xml.into_bytes());
    let mut bytes = Vec::new();
    package.write_to(&mut bytes).unwrap();
    litchi_ops::open_bytes(bytes).unwrap()
}

fn columns(file: &File) -> String {
    let package =
        litchi_opc::OpcPackage::from_bytes(&file.to_bytes().unwrap(), Default::default()).unwrap();
    let uri = litchi_opc::PackURI::new("/xl/worksheets/sheet1.xml").unwrap();
    let xml = String::from_utf8(package.get_part(&uri).unwrap().blob().to_vec()).unwrap();
    let start = xml.find("<cols>").map_or(0, |at| at + 6);
    let end = xml.find("</cols>").unwrap_or(start);
    xml[start..end].to_owned()
}

#[test]
fn columns_without_a_width_of_their_own_state_the_default_of_the_sheet() {
    use litchi_ops::{Key, NewNode};
    // Excel hides the columns of a record without a width.
    let defaults = r#"<sheetFormatPr defaultColWidth="20.5" defaultRowHeight="15"/>"#;
    let base = r#"<sheetFormatPr baseColWidth="10" defaultRowHeight="15"/>"#;
    for (head, width) in [("", "9.140625"), (base, "11.42578125"), (defaults, "20.5")] {
        let file = with_head(head);
        let added = file
            .add(
                "/sheet[1]",
                NewNode::wire("column").prop(Key::wire("hidden"), false),
            )
            .unwrap()
            .file;
        assert!(columns(&added).contains(&format!(r#"width="{width}"/>"#)));

        let outlined = file
            .set(COL_B, props! { Key::wire("outline") => 1 })
            .unwrap();
        let record = columns(&outlined);
        assert!(record.contains(&format!(r#"width="{width}""#)), "{record}");
        assert!(!record.contains("customWidth"), "{record}");
    }
}

#[test]
fn showing_a_column_gives_it_a_visible_width() {
    use litchi_ops::Key;
    for record in [
        r#"<col min="2" max="2" width="0" hidden="1" customWidth="1"/>"#,
        r#"<col min="2" max="2" hidden="1"/>"#,
        r#"<col min="2" max="2"/>"#,
    ] {
        let file = with_head(&format!("<cols>{record}</cols>"));
        let shown = file
            .set(COL_B, props! { Key::wire("hidden") => false })
            .unwrap();
        let after = columns(&shown);
        assert!(after.contains(r#"width="9.140625""#), "{record} {after}");
        for gone in ["hidden", "customWidth"] {
            assert!(!after.contains(gone), "{record} {after}");
        }
    }
    let own = r#"<col min="2" max="2" width="30" hidden="1" customWidth="1"/>"#;
    let shown = with_head(&format!("<cols>{own}</cols>"))
        .set(COL_B, props! { Key::wire("hidden") => false })
        .unwrap();
    let after = columns(&shown);
    assert!(after.contains(r#"width="30""#), "{after}");
    assert!(after.contains("customWidth"), "{after}");
}

//! Unified Numbers coverage: creation, renames, sheet and
//! table moves, formulas, display formats, comments, merged ranges, cell
//! removal, batch coalescing into one leaf commit per table, and the typed
//! gaps the leaf still has.

#![cfg(feature = "numbers")]

use litchi_core::FileFormat;
use litchi_core::selector::CellRange;
use litchi_ops::error::Source;
use litchi_ops::transaction::{Error as TransactionError, LimitKind, SemanticLimits};
use litchi_ops::view::{Column, Mode, Options, SheetRange};
use litchi_ops::{BatchItem, BatchMode, Code, File, NewNode, Placement, Props, create, props};

fn fixture(path: &str) -> std::path::PathBuf {
    std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers")
        .join(path)
}

fn read(path: &str) -> File {
    litchi_ops::open_bytes(std::fs::read(fixture(path)).expect("read fixture")).expect("open")
}

fn reopen(file: &File) -> File {
    litchi_ops::open_bytes(file.to_bytes().expect("publish")).expect("reopen")
}

fn prop(file: &File, path: &str, key: &str) -> Option<String> {
    let node = file.get(path).expect("path");
    let format = node.view().format().expect("format");
    format
        .into_iter()
        .find(|prop| prop.key() == key)
        .map(|prop| prop.value().to_string())
}

fn leaf(file: &File) -> litchi_numbers::Package {
    litchi_numbers::Package::from_bytes(&file.to_bytes().expect("publish")).expect("leaf reopen")
}

fn leaf_bytes(package: &litchi_numbers::Package) -> Vec<u8> {
    let mut bytes = Vec::new();
    package
        .write_to(&mut bytes)
        .expect("serialize leaf package");
    bytes
}

/// The full unified single-operation route: open a source package, dispatch
/// one selector-first write through `File`, and publish it.  The callgrind
/// probe below toggles this function so dispatch, facade, leaf commit and
/// serialization are all inside the measured region.
#[inline(never)]
fn cached_formula_unified_setup(source: &[u8]) -> Vec<u8> {
    litchi_ops::open_bytes(source.to_vec())
        .expect("open unified source")
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("formula") => "=B3+1", litchi_ops::Key::wire("cachedValue") => 2.0 },
        )
        .expect("unified cached formula")
        .to_bytes()
        .expect("publish unified source")
}

/// The direct leaf comparison route for the same single operation and source.
/// Its output is compared with the full `File` route before the ABBA loop.
#[inline(never)]
fn cached_formula_direct_setup(source: &[u8]) -> Vec<u8> {
    let expression =
        litchi_numbers::formula::Expression::parse("=B3+1").expect("formula expression");
    let cached = litchi_numbers::formula::CachedValue::number(2.0).expect("cached number");
    let package = litchi_numbers::Package::from_bytes(source)
        .expect("direct leaf source")
        .edit_table_cells(
            litchi_numbers::SheetSelector::index(0),
            litchi_numbers::TableSelector::index(0),
        )
        .expect("direct leaf editor")
        .set_formula_cached(litchi_numbers::At::new(2, 2), expression, cached)
        .expect("direct leaf cached formula")
        .commit()
        .expect("direct leaf cached commit")
        .into_package();
    leaf_bytes(&package)
}

/// Counted unified wrapper. The setup implementation has a distinct name so
/// exact callgrind globs cannot collect warm-up or output checks.
#[inline(never)]
fn unified_cached_formula_route(source: &[u8]) -> Vec<u8> {
    cached_formula_unified_setup(source)
}

/// Counted direct-leaf wrapper. The setup implementation has a distinct name
/// so exact callgrind globs cannot collect warm-up or output checks.
#[inline(never)]
fn direct_cached_formula_route(source: &[u8]) -> Vec<u8> {
    cached_formula_direct_setup(source)
}

#[test]
fn create_returns_a_deterministic_minimal_workbook() {
    let file = create(FileFormat::Numbers).expect("create");
    assert!(matches!(file, File::Numbers(_)));
    assert_eq!(prop(&file, "/", "sheetCount").as_deref(), Some("1"));
    assert_eq!(prop(&file, "/sheet[1]", "name").as_deref(), Some("Sheet 1"));
    assert_eq!(
        prop(&file, "/sheet[1]/table[1]", "rowCount").as_deref(),
        Some("10")
    );
    let again = create(FileFormat::Numbers).expect("create again");
    assert_eq!(file.to_bytes().unwrap(), again.to_bytes().unwrap());
    let edited = file
        .set(
            "/sheet[1]/table[1]/A1",
            props! { litchi_ops::Key::wire("value") => "fresh" },
        )
        .expect("write into the fresh workbook");
    let reopened = reopen(&edited);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/A1", "value").as_deref(),
        Some("fresh")
    );
    let numeric = reopened
        .set(
            "/sheet[1]/table[1]/A2",
            props! { litchi_ops::Key::wire("value") => 2 },
        )
        .expect("a number into the fresh workbook");
    let reopened = reopen(&numeric);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/A2", "value").as_deref(),
        Some("2")
    );
    let merged = reopened
        .add(
            "/sheet[1]/table[1]",
            NewNode::wire("mergeCell").prop(litchi_ops::Key::wire("ref"), "A3:B4"),
        )
        .expect("a merge into the fresh workbook")
        .into_file();
    assert_eq!(
        prop(&reopen(&merged), "/sheet[1]/table[1]", "mergeCount").as_deref(),
        Some("1")
    );
    // The blank's table owner carries the native table extents, so the
    // created workbook authors formulas.
    let formula = reopened
        .set(
            "/sheet[1]/table[1]/B2",
            props! { litchi_ops::Key::wire("formula") => "A2*3" },
        )
        .expect("a formula into the fresh workbook");
    assert_eq!(
        prop(&reopen(&formula), "/sheet[1]/table[1]/B2", "type").as_deref(),
        Some("formula")
    );
}

#[test]
fn renames_sheets_and_tables_in_one_names_transaction() {
    let file = read("table-relocation-native.numbers");
    let renamed = file
        .edit(|tx| {
            tx.set(
                "/sheet[1]",
                props! { litchi_ops::Key::wire("name") => "Inputs" },
            )?;
            tx.set(
                "/sheet[2]/table[1]",
                props! { litchi_ops::Key::wire("name") => "Results" },
            )?;
            Ok(())
        })
        .expect("renames")
        .into_file();
    let reopened = reopen(&renamed);
    assert_eq!(
        prop(&reopened, "/sheet[1]", "name").as_deref(),
        Some("Inputs")
    );
    assert_eq!(
        prop(&reopened, "/sheet[2]/table[1]", "name").as_deref(),
        Some("Results")
    );
    assert_eq!(
        prop(&reopened, "/Inputs/Table 1", "name").as_deref(),
        Some("Table 1")
    );
    let error = file
        .set("/sheet[1]", props! { litchi_ops::Key::wire("name") => "" })
        .expect_err("empty name");
    assert_eq!(error.code(), Code::InvalidValue);
    let error = file
        .set(
            "/sheet[1]",
            props! { litchi_ops::Key::wire("tableCount") => 3 },
        )
        .expect_err("read-only");
    assert_eq!(error.code(), Code::UnsupportedCapability);
}

#[test]
fn moves_sheets_and_relocates_tables() {
    let file = read("table-relocation-native.numbers");
    let moved = file
        .move_to("/sheet[2]", Placement::Start)
        .expect("sheet move");
    let reopened = reopen(&moved);
    assert_eq!(
        prop(&reopened, "/sheet[1]", "name").as_deref(),
        Some("Sheet 2")
    );
    assert_eq!(
        prop(&reopened, "/sheet[2]", "name").as_deref(),
        Some("Sheet 1")
    );

    let relocated = file
        .move_to(
            "/sheet[1]/table[1]",
            Placement::inside("/sheet[2]").expect("placement"),
        )
        .expect("table relocation");
    let reopened = reopen(&relocated);
    assert_eq!(
        prop(&reopened, "/sheet[1]", "tableCount").as_deref(),
        Some("0")
    );
    assert_eq!(
        prop(&reopened, "/sheet[2]/table[2]", "name").as_deref(),
        Some("Table 1")
    );
    // Within one sheet: the relocated table goes back first.
    let reordered = relocated
        .edit(|tx| tx.move_to("/sheet[2]/table[2]", Placement::Start))
        .expect("in-sheet order");
    let reopened = reopen(reordered.file());
    assert_eq!(
        prop(&reopened, "/sheet[2]/table[1]", "name").as_deref(),
        Some("Table 1")
    );
    let restored = reordered
        .patch()
        .inverse()
        .apply(reordered.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), relocated.to_bytes().unwrap());
}

#[test]
fn writes_formulas_through_the_formula_parser() {
    let file = read("basic.numbers");
    let edited = file
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("formula") => "=B3*2+1" },
        )
        .expect("formula");
    let reopened = reopen(&edited);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/C3", "type").as_deref(),
        Some("formula")
    );
    let formula = prop(&reopened, "/sheet[1]/table[1]/C3", "formula").expect("formula text");
    assert!(formula.contains("B3"), "{formula}");
    let error = file
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("formula") => "=1+" },
        )
        .expect_err("malformed");
    assert_eq!(error.code(), Code::InvalidValue);
    let error = file
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("formula") => "=VLOOKUP(A1)" },
        )
        .expect_err("unsupported function");
    assert!(
        matches!(
            error.code(),
            Code::UnsupportedCapability | Code::LimitExceeded
        ),
        "{error}"
    );
}

#[test]
fn typed_dates_and_durations_show_calendar_values_and_keep_stored_seconds() {
    for (name, address, kind, raw, shown) in [
        (
            "chart-arrangement-native.numbers",
            "B1",
            "date",
            "796694400",
            "2026-04-01",
        ),
        (
            "custom-datetime-native.numbers",
            "B2",
            "date",
            "725900645",
            "2024-01-02 15:04:05",
        ),
        (
            "duration-native.numbers",
            "B2",
            "duration",
            "5025",
            "1h 23m 45s",
        ),
    ] {
        let file = read(name);
        let path = format!("/sheet[1]/table[1]/{address}");
        assert_eq!(prop(&file, &path, "type").as_deref(), Some(kind));
        assert_eq!(prop(&file, &path, "value").as_deref(), Some(raw));
        assert_eq!(
            file.get(&path).unwrap().view().text().unwrap().as_deref(),
            Some(raw)
        );
        assert!(
            file.query(format!("cell[text={raw}]").as_str())
                .unwrap()
                .any(|node| node.unwrap().path().to_string() == path)
        );
        assert!(file.text().unwrap().lines().any(|line| line == shown));
        assert!(file.view(Mode::Text).unwrap().contains(shown));
        #[cfg(feature = "markdown")]
        {
            use litchi_ops::markdown::ToMarkdown;
            let markdown = file.to_markdown().unwrap();
            assert!(markdown.contains(&shown.replace('-', "\\-")), "{markdown}");
        }
    }
}

#[test]
fn failed_formula_is_an_error_in_both_worksheet_reads() {
    use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait, Worksheet as _};

    let file = read("cell-value-native.numbers");
    let workbook = file.workbook().unwrap();
    let sheet = WorkbookTrait::worksheet_by_index(&workbook, 0).unwrap();
    let b7 = sheet.cell(7, 2).unwrap();
    assert!(matches!(
        b7.value(),
        CellValue::Formula {formula, cached_value: Some(error), ..}
            if formula == "(1/0)" && error.as_ref() == &CellValue::Error("=(1/0)".into())
    ));
    let iterated = sheet
        .cells()
        .map(Result::unwrap)
        .find(|cell| cell.coordinate() == "B7")
        .unwrap();
    assert_eq!(iterated.value(), b7.value());
    assert_eq!(
        prop(&file, "/sheet[1]/table[1]/B7", "formula").as_deref(),
        Some("=(1/0)")
    );
    assert!(
        file.view(Mode::Text)
            .unwrap()
            .lines()
            .any(|line| line == "ERROR: =(1/0)")
    );
}

#[test]
fn a_scalar_edit_keeps_an_independent_formula_error_visible() {
    let file = read("cell-value-native.numbers");
    let edited = file
        .set(
            "/sheet[1]/table[1]/B2",
            props! { litchi_ops::Key::wire("value") => 90.5 },
        )
        .unwrap();
    let reopened = reopen(&edited);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/B6", "cachedValue").as_deref(),
        Some("91.5")
    );
    assert!(
        reopened
            .view(Mode::Text)
            .unwrap()
            .lines()
            .any(|line| line == "ERROR: =(1/0)")
    );
    assert!(
        reopened
            .set(
                "/sheet[1]/table[1]/C3",
                props! { litchi_ops::Key::wire("formula") => "=2" },
            )
            .is_err()
    );
}

#[test]
fn formula_selectors_keep_the_expression_and_can_match_the_saved_result() {
    let file = read("formula-events-native.numbers");
    for (address, shown) in [
        ("C2", "6"),
        ("C3", "北京"),
        ("B4", "Café北京"),
        ("C4", "48.5"),
    ] {
        let path = format!("/sheet[1]/table[1]/{address}");
        let node = file.get(&path).unwrap();
        assert_eq!(prop(&file, &path, "type").as_deref(), Some("formula"));
        let expression = prop(&file, &path, "formula").unwrap();
        assert!(expression.starts_with('='));
        assert_eq!(
            node.view().text().unwrap().as_deref(),
            Some(expression.as_str())
        );
        assert_eq!(prop(&file, &path, "cachedValue").as_deref(), Some(shown));
        assert!(
            file.view(Mode::Text)
                .unwrap()
                .lines()
                .any(|line| line == shown)
        );
    }
    for (predicate, matches) in [("text=6", false), ("cachedValue=6", true)] {
        let selector = format!("cell[{predicate}]");
        assert_eq!(
            file.query(selector.as_str())
                .unwrap()
                .any(|node| node.unwrap().path().to_string() == "/sheet[1]/table[1]/C2"),
            matches
        );
    }
}

#[test]
fn decimal_formula_results_keep_their_value_and_display_after_reopening() {
    let source = read("formula-budget-native.numbers");
    let target = "/sheet[1]/table[1]/C3";
    for (formula, cached) in [("=115/100", 1.15), ("=76428/100000", 0.76428)] {
        let edited = source
            .set(
                target,
                props! {
                    litchi_ops::Key::wire("formula") => formula,
                    litchi_ops::Key::wire("cachedValue") => cached
                },
            )
            .unwrap();
        let file = reopen(&edited);
        let expected = cached.to_string();
        assert_eq!(prop(&file, target, "cachedValue"), Some(expected.clone()));
        assert!(file.text().unwrap().lines().any(|line| line == expected));
        assert!(
            file.view(Mode::Text)
                .unwrap()
                .lines()
                .any(|line| line == expected)
        );
    }
}

#[test]
fn writes_cached_formulas_through_the_unified_route() {
    let source = read("formula-budget-native.numbers");
    let source_bytes = source.to_bytes().expect("source bytes");
    let expression =
        litchi_numbers::formula::Expression::parse("=B3+1").expect("formula expression");
    let cached = litchi_numbers::formula::CachedValue::number(2.0).expect("cached number");
    let direct = litchi_numbers::Package::from_bytes(&source_bytes)
        .expect("direct leaf source")
        .edit_table_cells(
            litchi_numbers::SheetSelector::index(0),
            litchi_numbers::TableSelector::index(0),
        )
        .expect("direct leaf editor")
        .set_formula_cached(
            litchi_numbers::At::new(2, 2),
            expression.clone(),
            cached.clone(),
        )
        .expect("direct cached formula")
        .commit()
        .expect("direct cached commit")
        .into_package();
    let direct_bytes = leaf_bytes(&direct);
    let uncached = litchi_numbers::Package::from_bytes(&source_bytes)
        .expect("uncached leaf source")
        .edit_table_cells(
            litchi_numbers::SheetSelector::index(0),
            litchi_numbers::TableSelector::index(0),
        )
        .expect("uncached leaf editor")
        .set_formula(litchi_numbers::At::new(2, 2), expression)
        .expect("direct uncached formula")
        .commit()
        .expect("direct uncached commit")
        .into_package();
    let uncached_bytes = leaf_bytes(&uncached);
    let unified_uncached = source
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("formula") => "=B3+1" },
        )
        .expect("uncached formula");
    assert_eq!(
        unified_uncached.to_bytes().expect("uncached unified bytes"),
        uncached_bytes,
        "formula-only authoring must remain on the uncached leaf route"
    );

    let edited = source
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("formula") => "=B3+1", litchi_ops::Key::wire("cachedValue") => 2.0 },
        )
        .expect("cached formula");
    assert_eq!(
        edited.to_bytes().expect("unified bytes"),
        direct_bytes,
        "unified cached authoring must use the direct leaf route"
    );
    let reopened = reopen(&edited);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/C3", "type").as_deref(),
        Some("formula")
    );
    assert!(
        prop(&reopened, "/sheet[1]/table[1]/C3", "formula")
            .expect("formula text")
            .contains("B3")
    );

    // Reapplying the exact formula and cache is a byte-exact no-op.
    let repeated = edited
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("formula") => "=B3+1", litchi_ops::Key::wire("cachedValue") => 2.0 },
        )
        .expect("cached no-op");
    assert_eq!(
        repeated.to_bytes().expect("repeated bytes"),
        edited.to_bytes().expect("edited bytes")
    );

    // The public transaction patch restores the immutable source exactly.
    let transaction = source
        .edit(|edit| {
            edit.set(
                "/sheet[1]/table[1]/C3",
                props! { litchi_ops::Key::wire("formula") => "=B3+1", litchi_ops::Key::wire("cachedValue") => 2.0 },
            )
        })
        .expect("cached transaction");
    let restored = transaction
        .patch()
        .inverse()
        .apply(transaction.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().expect("restored bytes"), source_bytes);
}

#[test]
fn cached_formula_repeated_casefolded_keys_keep_last_pair_and_reject_interleaved_value() {
    let source = read("formula-budget-native.numbers");
    let source_bytes = source.to_bytes().expect("source bytes");
    let assignments = Props::from_props(props! {
        litchi_ops::Key::wire("FoRmUlA") => "not a formula".to_owned(),
        litchi_ops::Key::wire("cAcHeDvAlUe") => vec!["ignored cache".to_owned()],
        litchi_ops::Key::wire("FORMULA") => "=B3+1".to_owned(),
        litchi_ops::Key::wire("CACHEDVALUE") => 2.0,
    })
    .expect("properties");
    assert_eq!(
        assignments
            .get(litchi_ops::Key::wire("formula"))
            .and_then(|value| value.as_text()),
        Some("=B3+1")
    );
    assert!(matches!(
        assignments.get(litchi_ops::Key::wire("cachedValue")),
        Some(litchi_ops::PropValue::Number(value)) if *value == 2.0
    ));
    let edited = source
        .set("/sheet[1]/table[1]/C3", &assignments)
        .expect("last case-folded formula/cache pair");
    assert_eq!(
        edited.to_bytes().expect("edited bytes"),
        direct_cached_formula_route(&source_bytes),
        "last case-folded formula/cache pair must win"
    );

    let interleaved = Props::from_props(props! {
        litchi_ops::Key::wire("formula") => "=B3+1",
        litchi_ops::Key::wire("cachedValue") => 2.0,
        litchi_ops::Key::wire("VaLuE") => "interleaved value".to_owned(),
    })
    .expect("interleaved properties");
    assert_eq!(
        interleaved
            .get(litchi_ops::Key::wire("value"))
            .and_then(|value| value.as_text()),
        Some("interleaved value")
    );
    let error = source
        .set("/sheet[1]/table[1]/C3", &interleaved)
        .expect_err("a value and formula cache on one cell are not one leaf change");
    assert_eq!(error.code(), Code::InvalidValue);
    assert_eq!(source.to_bytes().expect("unchanged source"), source_bytes);
}

#[test]
fn cached_formula_operation_limit_precedes_parse_and_cache_allocations() {
    let source = read("formula-budget-native.numbers");
    let before = source.to_bytes().expect("source bytes");
    let limits = SemanticLimits::builder()
        .max_operations(1)
        .expect("one-operation limit")
        .build()
        .expect("valid limits");
    let malformed_and_large = props! {
        litchi_ops::Key::wire("formula") => format!("not a formula {}", "x".repeat(128 * 1024)),
        litchi_ops::Key::wire("cachedValue") => "x".repeat(128 * 1024),
    };
    let error = source
        .edit_with_options(
            litchi_ops::EditOptions::new().semantic_limits(limits),
            |edit| edit.set("/sheet[1]/table[1]/C3", malformed_and_large),
        )
        .expect_err("operation admission must precede formula/cache parsing");
    assert_eq!(error.code(), Code::LimitExceeded);
    assert!(matches!(
        error.leaf(),
        Source::Transaction(TransactionError::Limit {
            kind: LimitKind::Operations,
            observed: 2,
            maximum: 1,
        })
    ));
    assert_eq!(source.to_bytes().expect("unchanged source"), before);
}

/// Full `File` versus direct-leaf release instruction probe for one cached
/// formula write.  Run explicitly under pinned callgrind; no wall-clock
/// timing is part of this probe.
#[test]
#[ignore = "release callgrind ABBA probe; run explicitly"]
fn cached_formula_full_file_cost_abba() {
    let source = std::fs::read(fixture("formula-budget-native.numbers"))
        .expect("read formula budget fixture");
    let direct = cached_formula_direct_setup(&source);
    assert_eq!(
        cached_formula_unified_setup(&source),
        direct,
        "full unified output must equal direct leaf output"
    );
    for route in [0_u8, 1, 1, 0] {
        let output = if route == 0 {
            unified_cached_formula_route(&source)
        } else {
            direct_cached_formula_route(&source)
        };
        assert_eq!(output, direct, "cached formula ABBA output must be exact");
        std::hint::black_box(output);
    }
}

#[test]
fn cached_formula_inputs_refuse_without_mutation() {
    let source = read("basic.numbers");
    let before = source.to_bytes().expect("source bytes");
    let cached_only = source
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("cachedValue") => 43.0 },
        )
        .expect_err("cache without formula");
    assert_eq!(cached_only.code(), Code::InvalidArgument);
    let null_formula = source
        .set(
            "/sheet[1]/table[1]/C3",
            props! {
                litchi_ops::Key::wire("formula") => litchi_ops::PropValue::Null,
                litchi_ops::Key::wire("cachedValue") => 43.0
            },
        )
        .expect_err("null formula with cache");
    assert_eq!(null_formula.code(), Code::InvalidArgument);
    let null_cache = source
        .set(
            "/sheet[1]/table[1]/C3",
            props! {
                litchi_ops::Key::wire("formula") => "=B3+1",
                litchi_ops::Key::wire("cachedValue") => litchi_ops::PropValue::Null
            },
        )
        .expect_err("null cache");
    assert_eq!(null_cache.code(), Code::InvalidValue);
    let unsupported_cache = source
        .set(
            "/sheet[1]/table[1]/C3",
            props! {
                litchi_ops::Key::wire("formula") => "=B3+1",
                litchi_ops::Key::wire("cachedValue") => vec!["not a scalar".to_owned()]
            },
        )
        .expect_err("unsupported cache kind");
    assert_eq!(unsupported_cache.code(), Code::InvalidValue);
    let non_finite = source
        .set(
            "/sheet[1]/table[1]/C3",
            props! { litchi_ops::Key::wire("formula") => "=B3+1", litchi_ops::Key::wire("cachedValue") => f64::NAN },
        )
        .expect_err("non-finite cache");
    assert_eq!(non_finite.code(), Code::InvalidValue);
    assert_eq!(source.to_bytes().expect("unchanged source"), before);
}

#[test]
fn custom_number_format_is_a_different_family() {
    let file = read("custom-number-native.numbers");
    let original = file.to_bytes().expect("original");
    for code in ["General", "0.00", "0%"] {
        let error = file
            .set(
                "/sheet[1]/table[1]/B2",
                props! { litchi_ops::Key::wire("numberFormat") => code },
            )
            .expect_err("custom format must be edited through the custom format API");
        assert_eq!(error.code(), Code::UnsupportedType, "{code}");
    }
    assert_eq!(file.to_bytes().expect("preserved"), original);
}

#[test]
fn sets_display_formats() {
    let file = read("basic.numbers");
    let edited = file
        .set(
            "/sheet[1]/table[1]/B3",
            props! { litchi_ops::Key::wire("numberFormat") => "#,##0.00" },
        )
        .expect("decimal format");
    let package = leaf(&edited);
    let format = package
        .table_cell_number_format(0, 0, litchi_numbers::At::new(2, 1))
        .expect("read format")
        .expect("explicit format");
    assert_eq!(
        format.thousands_separator(),
        litchi_numbers::cell::data_format::ThousandsSeparator::Shown
    );
    let error = file
        .set(
            "/sheet[1]/table[1]/B3",
            props! { litchi_ops::Key::wire("numberFormat") => "0.0x" },
        )
        .expect_err("format code");
    assert_eq!(error.code(), Code::InvalidValue);
}

/// Cell comments are read, set, added and removed, on native
/// packages (their lists, tiles and authors in members of their own) and
/// on a created workbook.
#[test]
fn cell_comments_are_read_set_added_and_removed() {
    let native = read("comment-reader-native-created.numbers");
    let commented = native
        .query("cell")
        .expect("query")
        .filter_map(|node| node.ok())
        .find(|node| {
            node.view()
                .format()
                .expect("format")
                .into_iter()
                .any(|prop| prop.key() == "comment")
        })
        .map(|node| node.path().to_string())
        .expect("a natively commented cell");
    // Replace, clear, and set again.
    let replaced = native
        .set(
            &commented,
            props! { litchi_ops::Key::wire("comment") => "replaced" },
        )
        .expect("replace a native comment");
    assert_eq!(
        prop(&reopen(&replaced), &commented, "comment").as_deref(),
        Some("replaced")
    );
    let cleared = replaced
        .set(
            &commented,
            props! { litchi_ops::Key::wire("comment") => litchi_ops::PropValue::Null },
        )
        .expect("clear");
    assert_eq!(prop(&reopen(&cleared), &commented, "comment"), None);
    let removed = native
        .remove(&format!("{commented}/comment"))
        .expect("remove the comment");
    assert_eq!(prop(&reopen(&removed), &commented, "comment"), None);
    // An empty cell in a row its tile does not store takes a
    // comment too.
    let basic = read("basic.numbers");
    let last = "/sheet[1]/table[1]/G22";
    let commented_empty = basic
        .set(
            last,
            props! { litchi_ops::Key::wire("comment") => "on an empty cell" },
        )
        .expect("comment an empty cell");
    assert_eq!(
        prop(&reopen(&commented_empty), last, "comment").as_deref(),
        Some("on an empty cell")
    );

    for file in [
        read("basic.numbers"),
        create(FileFormat::Numbers)
            .expect("create")
            .set(
                "/sheet[1]/table[1]/B2",
                props! { litchi_ops::Key::wire("value") => 1 },
            )
            .expect("value"),
    ] {
        let added = file
            .add(
                "/sheet[1]/table[1]/B2",
                NewNode::wire("comment").prop(litchi_ops::Key::wire("text"), "check me"),
            )
            .expect("add a comment");
        assert_eq!(added.path.to_string(), "/sheet[1]/table[1]/B2");
        let reopened = reopen(&added.file);
        assert_eq!(
            prop(&reopened, "/sheet[1]/table[1]/B2", "comment").as_deref(),
            Some("check me")
        );
        let edit = file
            .edit(|tx| {
                tx.add(
                    "/sheet[1]/table[1]/B2",
                    NewNode::wire("comment").prop(litchi_ops::Key::wire("text"), "check me"),
                )
                .map(|_| ())
            })
            .expect("add in a transaction");
        let restored = edit.patch().inverse().apply(edit.file()).expect("inverse");
        assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
        let error = reopened
            .add(
                "/sheet[1]/table[1]/B2",
                NewNode::wire("comment").prop(litchi_ops::Key::wire("text"), "twice"),
            )
            .expect_err("one comment per cell");
        assert_eq!(error.code(), Code::InvalidArgument);
        let edited = reopened
            .set(
                "/sheet[1]/table[1]/B2",
                props! { litchi_ops::Key::wire("comment") => "edited" },
            )
            .expect("edit");
        assert_eq!(
            prop(&reopen(&edited), "/sheet[1]/table[1]/B2", "comment").as_deref(),
            Some("edited")
        );
        let gone = edited
            .remove("/sheet[1]/table[1]/B2/comment")
            .expect("remove");
        assert_eq!(
            prop(&reopen(&gone), "/sheet[1]/table[1]/B2", "comment"),
            None
        );
    }
}

#[test]
fn numbers_cell_comment_schema_is_clearable() {
    let property = litchi_ops::schema(FileFormat::Numbers)
        .element(litchi_ops::ElementKind::Cell)
        .expect("cell schema")
        .property(litchi_ops::Key::wire("comment"))
        .expect("comment schema");
    assert!(property.get());
    assert!(property.set());
    assert!(property.clearable());
    assert!(!property.add());
}

#[test]
fn adds_and_removes_merged_ranges() {
    let file = read("basic.numbers");
    let added = file
        .add(
            "/sheet[1]/table[1]",
            NewNode::wire("mergeCell").prop(litchi_ops::Key::wire("ref"), "D5:E6"),
        )
        .expect("merge");
    assert_eq!(added.path.to_string(), "/sheet[1]/table[1]/mergeCell[1]");
    let merged = reopen(&added.into_file());
    assert_eq!(
        prop(&merged, "/sheet[1]/table[1]/mergeCell[1]", "ref").as_deref(),
        Some("D5:E6")
    );
    assert_eq!(
        prop(&merged, "/sheet[1]/table[1]", "mergeCount").as_deref(),
        Some("1")
    );
    let removed = merged
        .remove("/sheet[1]/table[1]/mergeCell[1]")
        .expect("unmerge");
    let reopened = reopen(&removed);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]", "mergeCount").as_deref(),
        Some("0")
    );
    assert!(!reopened.to_bytes().unwrap().is_empty());

    let native = read("table-merges-native.numbers");
    assert_eq!(
        prop(&native, "/sheet[1]/table[1]", "mergeCount").as_deref(),
        Some("1")
    );
}

#[test]
fn removing_a_cell_clears_it() {
    let file = read("basic.numbers");
    let cleared = file.remove("/sheet[1]/table[1]/B3").expect("clear");
    let reopened = reopen(&cleared);
    assert!(
        reopened
            .find("/sheet[1]/table[1]/B3")
            .expect("find")
            .is_none_or(
                |node| prop(&reopened, &node.path().to_string(), "type").as_deref()
                    == Some("empty")
            )
    );
}

fn batch_set(path: String, properties: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new("set");
    item.path = Some(path.into());
    item.props = Some(properties);
    item
}

#[test]
fn batch_cell_sets_share_one_leaf_commit_per_table() {
    let file = read("basic.numbers");
    let items: Vec<_> = (0..40)
        .map(|index| {
            let row = index % 20 + 3;
            let column = ["C", "D"][index / 20];
            batch_set(
                format!("/sheet[1]/table[1]/{column}{row}"),
                Props::new().with(litchi_ops::Key::wire("value"), index as i64),
            )
        })
        .collect();
    let commit = file.batch(items, BatchMode::Atomic).expect("batch");
    assert_eq!(commit.diagnostics().operations(), 40);
    assert_eq!(commit.diagnostics().commits(), 1);
    let reopened = reopen(commit.file());
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/D22", "value").as_deref(),
        Some("39")
    );

    // A repeated cell closes the run: two commits, last write wins.
    let commit = file
        .edit(|tx| {
            tx.set(
                "/sheet[1]/table[1]/C4",
                props! { litchi_ops::Key::wire("value") => 1 },
            )?;
            tx.set(
                "/sheet[1]/table[1]/C4",
                props! { litchi_ops::Key::wire("value") => 2 },
            )?;
            Ok(())
        })
        .expect("repeated");
    assert_eq!(commit.diagnostics().commits(), 2);
    assert_eq!(
        prop(commit.file(), "/sheet[1]/table[1]/C4", "value").as_deref(),
        Some("2")
    );
    let restored = commit
        .patch()
        .inverse()
        .apply(commit.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
}

#[test]
fn sheets_and_tables_are_added_and_removed() {
    let file = create(FileFormat::Numbers).expect("create");
    // A sheet, placed first, with a default name.
    let added = file
        .add("/", NewNode::wire("sheet").at(Placement::Start))
        .expect("add sheet");
    assert_eq!(added.path.to_string(), "/sheet[1]");
    let reopened = reopen(&added.file);
    assert_eq!(
        prop(&reopened, "/sheet[1]", "name").as_deref(),
        Some("Sheet 2")
    );
    assert_eq!(prop(&reopened, "/", "sheetCount").as_deref(), Some("2"));
    // A table in it, sized and named.
    let table = added
        .file
        .add(
            "/sheet[1]",
            NewNode::wire("table")
                .prop(litchi_ops::Key::wire("name"), "Data")
                .prop(litchi_ops::Key::wire("rowCount"), 4_i64)
                .prop(litchi_ops::Key::wire("columnCount"), 3_i64),
        )
        .expect("add table");
    assert_eq!(table.path.to_string(), "/sheet[1]/table[1]");
    let reopened = reopen(&table.file);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]", "name").as_deref(),
        Some("Data")
    );
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]", "rowCount").as_deref(),
        Some("4")
    );
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]", "columnCount").as_deref(),
        Some("3")
    );
    // It takes values.
    let written = table
        .file
        .set(
            "/sheet[1]/table[1]/B2",
            props! { litchi_ops::Key::wire("value") => 7_i64 },
        )
        .expect("value");
    assert_eq!(
        prop(&reopen(&written), "/sheet[1]/table[1]/B2", "value").as_deref(),
        Some("7")
    );
    // A second table placed before the first.
    let before = table
        .file
        .add(
            "/sheet[1]",
            NewNode::wire("table").at(Placement::before("/sheet[1]/table[1]").expect("placement")),
        )
        .expect("placed table");
    assert_eq!(before.path.to_string(), "/sheet[1]/table[1]");
    assert_eq!(
        prop(&reopen(&before.file), "/sheet[1]/table[2]", "name").as_deref(),
        Some("Data")
    );
    // Remove the table, then the sheet; each inverse restores the bytes.
    let removed = table
        .file
        .edit(|tx| tx.remove("/sheet[1]/table[1]"))
        .expect("remove table");
    assert_eq!(
        prop(&reopen(removed.file()), "/sheet[1]", "tableCount").as_deref(),
        Some("0")
    );
    let restored = removed
        .patch()
        .inverse()
        .apply(removed.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), table.file.to_bytes().unwrap());
    let gone = table
        .file
        .remove("/sheet[1]")
        .expect("remove sheet with its table");
    let reopened = reopen(&gone);
    assert_eq!(prop(&reopened, "/", "sheetCount").as_deref(), Some("1"));
    // The last sheet stays.
    let error = reopened.remove("/sheet[1]").expect_err("last sheet");
    assert_eq!(error.code(), Code::InvalidArgument);
    let error = file
        .add(
            "/",
            NewNode::wire("sheet").prop(litchi_ops::Key::wire("name"), "Sheet 1"),
        )
        .expect_err("duplicate");
    assert_eq!(error.code(), Code::InvalidValue);
}

#[test]
fn corpus_tables_round_trip_through_add_and_remove() {
    let mut round_trips = 0;
    for entry in std::fs::read_dir(fixture("")).expect("corpus") {
        let path = entry.expect("entry").path();
        if path
            .extension()
            .is_none_or(|extension| extension != "numbers")
        {
            continue;
        }
        let file = litchi_ops::open_bytes(std::fs::read(&path).expect("read")).expect("open");
        let before = snapshot(&file);
        let added = file
            .add("/sheet[1]", NewNode::wire("table"))
            .unwrap_or_else(|error| panic!("{}: {error}", path.display()));
        match added.file.remove(added.path.to_string().as_str()) {
            Ok(removed) => {
                assert_eq!(snapshot(&reopen(&removed)), before, "{}", path.display());
                round_trips += 1;
            },
            Err(error) => assert_eq!(
                error.code(),
                Code::UnsupportedCapability,
                "{}",
                path.display()
            ),
        }
    }
    assert!(round_trips > 30, "{round_trips}");
}

/// The tree of a file, as `(path, value)` pairs of every cell and the
/// sheet and table names: what a structural round trip must restore.
fn snapshot(file: &File) -> Vec<(String, Option<String>, Option<String>)> {
    let mut out = Vec::new();
    for node in file.query("sheet, table, cell").expect("query") {
        let node = node.expect("node");
        let path = node.path().to_string();
        out.push((
            path.clone(),
            prop(file, &path, "name"),
            prop(file, &path, "value"),
        ));
    }
    out
}

/// Every Numbers corpus file: a merge added and removed, a rename and its
/// revert, and (on multi-sheet workbooks) a sheet move and its revert either
/// restore the workbook's reads exactly or refuse with a typed code.
#[test]
fn structural_round_trips_over_the_corpus() {
    let mut files = 0;
    let mut merged = 0;
    let mut moved = 0;
    let mut refusals = Vec::new();
    let mut entries: Vec<_> = std::fs::read_dir(fixture(""))
        .expect("corpus")
        .map(|entry| entry.expect("entry").path())
        .filter(|path| path.extension().is_some_and(|ext| ext == "numbers") && path.is_file())
        .collect();
    entries.sort();
    for path in entries {
        let name = path.file_name().unwrap().to_string_lossy().into_owned();
        let file = litchi_ops::open_bytes(std::fs::read(&path).unwrap()).expect("open");
        let before = snapshot(&file);
        files += 1;

        let renamed = file
            .set(
                "/sheet[1]",
                props! { litchi_ops::Key::wire("name") => "Round trip" },
            )
            .and_then(|file| {
                let original = prop(&file.clone(), "/sheet[1]", "name");
                assert_eq!(original.as_deref(), Some("Round trip"));
                let back = before[0].1.clone().unwrap_or_default();
                file.set(
                    "/sheet[1]",
                    props! { litchi_ops::Key::wire("name") => back.as_str() },
                )
            });
        match renamed {
            Ok(file) => assert_eq!(snapshot(&reopen(&file)), before, "{name}: rename"),
            Err(error) => refusals.push(format!("{name} rename: {}", error.code())),
        }

        if prop(&file, "/sheet[1]", "tableCount").as_deref() != Some("0") {
            let rows: u32 = prop(&file, "/sheet[1]/table[1]", "rowCount")
                .and_then(|rows| rows.parse().ok())
                .unwrap_or(0);
            if rows >= 2 {
                let range = format!("A{}:A{rows}", rows - 1);
                let added = file.add(
                    "/sheet[1]/table[1]",
                    NewNode::wire("mergeCell").prop(litchi_ops::Key::wire("ref"), range.as_str()),
                );
                match added.and_then(|added| {
                    let path = added.path.to_string();
                    added.into_file().remove(path.as_str())
                }) {
                    Ok(file) => {
                        assert_eq!(snapshot(&reopen(&file)), before, "{name}: merge");
                        merged += 1;
                    },
                    Err(error) => refusals.push(format!("{name} merge: {}", error.code())),
                }
            }
        }

        if prop(&file, "/", "sheetCount").and_then(|count| count.parse::<usize>().ok()) >= Some(2) {
            match file
                .move_to("/sheet[2]", Placement::Start)
                .and_then(|file| file.move_to("/sheet[2]", Placement::Start))
            {
                Ok(file) => {
                    assert_eq!(snapshot(&reopen(&file)), before, "{name}: sheet move");
                    moved += 1;
                },
                Err(error) => refusals.push(format!("{name} move: {}", error.code())),
            }
        }
    }
    for refusal in &refusals {
        assert!(
            refusal.ends_with("unsupported_capability")
                || refusal.ends_with("document_protected")
                || refusal.ends_with("invalid_input"),
            "untyped refusal {refusal}"
        );
    }
    eprintln!(
        "numbers structural round trips: {files} files, {merged} merge round trips, {moved} sheet-move round trips, refusals: {refusals:?}"
    );
    assert!(
        files >= 30 && merged * 2 >= files,
        "{merged} of {files} merged"
    );
}

#[test]
fn rows_and_columns_are_inserted_and_removed() {
    let file = create(FileFormat::Numbers).expect("create");
    let filled = file
        .edit(|tx| {
            tx.set(
                "/sheet[1]/table[1]/B2",
                props! { litchi_ops::Key::wire("value") => "b2" },
            )?;
            tx.set(
                "/sheet[1]/table[1]/B3",
                props! { litchi_ops::Key::wire("value") => 3 },
            )?;
            tx.set(
                "/sheet[1]/table[1]/D3",
                props! { litchi_ops::Key::wire("value") => "d3" },
            )?;
            Ok(())
        })
        .expect("values")
        .into_file();
    let rows = prop(&filled, "/sheet[1]/table[1]", "rowCount").expect("rows");
    let rows: usize = rows.parse().expect("count");
    // A row before row 3 (zero-based position 2), then filled.
    let added = filled
        .add(
            "/sheet[1]/table[1]",
            NewNode::wire("row").at(Placement::Position(litchi_core::Position::new(2))),
        )
        .expect("insert a row");
    assert_eq!(added.path.to_string(), "/sheet[1]/table[1]/row[3]");
    let reopened = reopen(&added.file);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]", "rowCount"),
        Some((rows + 1).to_string())
    );
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/B4", "value").as_deref(),
        Some("3")
    );
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/B2", "value").as_deref(),
        Some("b2")
    );
    let written = reopened
        .set(
            "/sheet[1]/table[1]/A3",
            props! { litchi_ops::Key::wire("value") => "new" },
        )
        .expect("the new row takes a value");
    assert_eq!(
        prop(&reopen(&written), "/sheet[1]/table[1]/A3", "value").as_deref(),
        Some("new")
    );
    // The inverse restores the bytes.
    let edited = filled
        .edit(|tx| {
            tx.add("/sheet[1]/table[1]", NewNode::wire("row"))
                .map(|_| ())
        })
        .expect("append a row");
    let restored = edited
        .patch()
        .inverse()
        .apply(edited.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), filled.to_bytes().unwrap());
    // Removing row 3 drops its cells and moves the rest up.
    let removed = filled
        .remove("/sheet[1]/table[1]/row[3]")
        .expect("remove a row");
    let reopened = reopen(&removed);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]", "rowCount"),
        Some((rows - 1).to_string())
    );
    assert!(
        reopened.get("/sheet[1]/table[1]/D3").is_err()
            || prop(&reopened, "/sheet[1]/table[1]/D3", "value").is_none()
    );
    // A column appended, one placed first, and one removed.
    let appended = filled
        .add("/sheet[1]/table[1]", NewNode::wire("col"))
        .expect("append a column");
    let columns = prop(&filled, "/sheet[1]/table[1]", "columnCount").expect("columns");
    let columns: usize = columns.parse().expect("count");
    assert_eq!(
        appended.path.to_string(),
        format!("/sheet[1]/table[1]/col[{}]", columns + 1)
    );
    let first = filled
        .add(
            "/sheet[1]/table[1]",
            NewNode::wire("column").at(Placement::Start),
        )
        .expect("a header column");
    let reopened = reopen(&first.file);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/C2", "value").as_deref(),
        Some("b2")
    );
    let dropped = filled
        .remove("/sheet[1]/table[1]/col[2]")
        .expect("remove a column");
    let reopened = reopen(&dropped);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/C3", "value").as_deref(),
        Some("d3")
    );
    // Typed refusals.
    let error = filled
        .remove(&format!("/sheet[1]/table[1]/row[{}]", rows + 5))
        .expect_err("no such row");
    assert_eq!(error.code(), Code::PathNotFound);
    let error = filled
        .add("/sheet[1]", NewNode::wire("row"))
        .expect_err("rows go under a table");
    assert_eq!(error.code(), Code::InvalidArgument);
    let error = read("formula-arena-native.numbers")
        .add("/sheet[1]/table[1]", NewNode::wire("row"))
        .expect_err("formulas");
    assert_eq!(error.code(), Code::UnsupportedCapability);
}

/// Rows and columns of a table with formulas move the
/// formulas' references; removing a row a formula reads is refused.
#[test]
fn rows_and_columns_move_formula_references() {
    let file = create(FileFormat::Numbers)
        .expect("create")
        .edit(|tx| {
            tx.set(
                "/sheet[1]/table[1]/B2",
                props! { litchi_ops::Key::wire("value") => 1 },
            )?;
            tx.set(
                "/sheet[1]/table[1]/B3",
                props! { litchi_ops::Key::wire("value") => 2 },
            )?;
            tx.set(
                "/sheet[1]/table[1]/C3",
                props! { litchi_ops::Key::wire("value") => 3 },
            )?;
            tx.set(
                "/sheet[1]/table[1]/D2",
                props! { litchi_ops::Key::wire("formula") => "=SUM($B$2:B3)+C3" },
            )?;
            Ok(())
        })
        .expect("formulas")
        .into_file();
    let added = file
        .add(
            "/sheet[1]/table[1]",
            NewNode::wire("row").at(Placement::Position(litchi_core::Position::new(2))),
        )
        .expect("insert a row under formulas");
    let reopened = reopen(&added.file);
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[1]/D2", "formula").as_deref(),
        Some("=(SUM($B$2:B4)+C4)")
    );
    let column = file
        .add(
            "/sheet[1]/table[1]",
            NewNode::wire("col").at(Placement::Position(litchi_core::Position::new(2))),
        )
        .expect("insert a column under formulas");
    assert_eq!(
        prop(&reopen(&column.file), "/sheet[1]/table[1]/E2", "formula").as_deref(),
        Some("=(SUM($B$2:B3)+D3)")
    );
    let edited = file
        .edit(|tx| {
            tx.add("/sheet[1]/table[1]", NewNode::wire("row"))
                .map(|_| ())
        })
        .expect("append a row");
    let restored = edited
        .patch()
        .inverse()
        .apply(edited.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), file.to_bytes().unwrap());
    // Removing row 3, which the formula reads, shrinks its
    // range and turns the reference to C3 into #REF!.
    let removed = file
        .remove("/sheet[1]/table[1]/row[3]")
        .expect("remove a read row");
    assert_eq!(
        prop(&reopen(&removed), "/sheet[1]/table[1]/D2", "formula").as_deref(),
        Some("=(SUM($B$2:B2)+#REF!)")
    );
}

#[test]
fn cell_fonts_are_written() {
    let file = create(FileFormat::Numbers)
        .expect("create")
        .set(
            "/sheet[1]/table[1]/B2",
            props! { litchi_ops::Key::wire("value") => "styled" },
        )
        .expect("value");
    let styled = file
        .set(
            "/sheet[1]/table[1]/B2",
            props! {
                litchi_ops::Key::wire("font.bold") => true,
                litchi_ops::Key::wire("font.italic") => true,
                litchi_ops::Key::wire("font.size") => "16pt",
                litchi_ops::Key::wire("font.color") => "FF0000",
                litchi_ops::Key::wire("font.name") => "Helvetica",
            },
        )
        .expect("font");
    let package = leaf(&styled);
    let style = package
        .table_cell_text_style(0, 0, litchi_numbers::At::new(1, 1))
        .expect("style");
    assert_eq!(style.bold, Some(true));
    assert_eq!(style.italic, Some(true));
    assert_eq!(style.size, Some(16.0));
    assert_eq!(style.color, Some([255, 0, 0]));
    assert_eq!(style.font_name.as_deref(), Some("Helvetica"));
    assert_eq!(
        prop(&reopen(&styled), "/sheet[1]/table[1]/B2", "value").as_deref(),
        Some("styled")
    );
    let batch = file
        .batch(
            vec![
                batch_set(
                    "/sheet[1]/table[1]/B2".to_owned(),
                    Props::new().with(litchi_ops::Key::wire("font.bold"), true),
                ),
                batch_set(
                    "/sheet[1]/table[1]/C3".to_owned(),
                    Props::new().with(litchi_ops::Key::wire("value"), 3_i64),
                ),
            ],
            BatchMode::Atomic,
        )
        .expect("batch");
    let package = leaf(batch.file());
    assert_eq!(
        package
            .table_cell_text_style(0, 0, litchi_numbers::At::new(1, 1))
            .expect("style")
            .bold,
        Some(true)
    );
    // An empty cell takes a style-only cell.
    let styled_empty = file
        .set(
            "/sheet[1]/table[1]/D4",
            props! { litchi_ops::Key::wire("font.bold") => true },
        )
        .expect("empty cell");
    assert_eq!(
        leaf(&styled_empty)
            .table_cell_text_style(0, 0, litchi_numbers::At::new(3, 3))
            .expect("style")
            .bold,
        Some(true)
    );
}

/// Three sheets; the first holds the tables `Table 1`, `B` and `C`, the
/// second none, the third `Z`.
fn three_sheets() -> File {
    let mut file = create(FileFormat::Numbers).expect("create");
    for _ in 0..2 {
        file = file
            .add("/", NewNode::wire("sheet").at(Placement::End))
            .expect("add sheet")
            .into_file();
    }
    for (sheet, name) in [("/sheet[1]", "B"), ("/sheet[1]", "C"), ("/sheet[3]", "Z")] {
        file = file
            .add(
                sheet,
                NewNode::wire("table").prop(litchi_ops::Key::wire("name"), name),
            )
            .expect("add table")
            .into_file();
    }
    file
}

fn names(file: &File, paths: &[&str]) -> Vec<Option<String>> {
    let file = reopen(file);
    paths.iter().map(|path| prop(&file, path, "name")).collect()
}

/// Sheets and tables swap atomically, each swap equals its two moves
/// applied one at a time, and the patch inverts to the exact source bytes.
#[test]
fn swaps_sheets_and_tables() {
    let file = three_sheets();
    let source = file.to_bytes().unwrap();
    let sheets = ["/sheet[1]", "/sheet[2]", "/sheet[3]"];

    // Sheets: the first takes the third's place, then the third the first's.
    let swapped = file
        .edit(|tx| tx.swap("/sheet[1]", "/sheet[3]"))
        .expect("swap sheets");
    assert_eq!(
        names(swapped.file(), &sheets),
        [
            Some("Sheet 3".into()),
            Some("Sheet 2".into()),
            Some("Sheet 1".into())
        ]
    );
    let moved = file
        .move_to("/sheet[1]", Placement::End)
        .and_then(|file| file.move_to("/sheet[2]", Placement::Start))
        .expect("two moves");
    assert_eq!(
        swapped.file().to_bytes().unwrap(),
        moved.to_bytes().unwrap()
    );
    let reversed = file
        .swap("/sheet[3]", "/sheet[1]")
        .expect("reversed operands");
    assert_eq!(reversed.to_bytes().unwrap(), moved.to_bytes().unwrap());
    let restored = swapped
        .patch()
        .inverse()
        .apply(swapped.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), source);
    // An element swapped with itself is an exact no-op.
    let same = file
        .edit(|tx| tx.swap("/sheet[2]", "/Sheet 2"))
        .expect("self swap");
    assert!(!same.diagnostics().changed());
    assert_eq!(same.file().to_bytes().unwrap(), source);

    // Tables of one sheet.
    let tables = [
        "/sheet[1]/table[1]",
        "/sheet[1]/table[2]",
        "/sheet[1]/table[3]",
    ];
    let swapped = file
        .edit(|tx| tx.swap("/sheet[1]/table[1]", "/sheet[1]/table[3]"))
        .expect("swap tables");
    assert_eq!(
        names(swapped.file(), &tables),
        [Some("C".into()), Some("B".into()), Some("Table 1".into())]
    );
    let moved = file
        .move_to("/sheet[1]/table[1]", Placement::End)
        .and_then(|file| file.move_to("/sheet[1]/table[2]", Placement::Start))
        .expect("two moves");
    assert_eq!(
        swapped.file().to_bytes().unwrap(),
        moved.to_bytes().unwrap()
    );
    let restored = swapped
        .patch()
        .inverse()
        .apply(swapped.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), source);

    // Tables of two sheets: each takes the other's place.
    let swapped = file
        .edit(|tx| tx.swap("/sheet[1]/table[2]", "/sheet[3]/table[1]"))
        .expect("swap across sheets");
    assert_eq!(
        names(
            swapped.file(),
            &[
                "/sheet[1]/table[1]",
                "/sheet[1]/table[2]",
                "/sheet[1]/table[3]",
                "/sheet[3]/table[1]"
            ]
        ),
        [
            Some("Table 1".into()),
            Some("Z".into()),
            Some("C".into()),
            Some("B".into())
        ]
    );
    let moved = file
        .move_to(
            "/sheet[1]/table[2]",
            Placement::inside("/sheet[3]").expect("placement"),
        )
        .and_then(|file| file.move_to("/sheet[3]/table[1]", Placement::inside("/sheet[1]")?))
        .and_then(|file| {
            file.move_to(
                "/sheet[1]/table[3]",
                Placement::Position(litchi_core::Position::new(1)),
            )
        })
        .and_then(|file| file.move_to("/sheet[3]/table[1]", Placement::Start))
        .expect("relocations and moves");
    assert_eq!(
        swapped.file().to_bytes().unwrap(),
        moved.to_bytes().unwrap()
    );
    let restored = swapped
        .patch()
        .inverse()
        .apply(swapped.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), source);
    // Two tables of one name in two sheets.
    let renamed = file
        .set(
            "/sheet[3]/table[1]",
            props! { litchi_ops::Key::wire("name") => "Table 1" },
        )
        .expect("rename");
    // A move into a sheet that holds the name is refused, typed.
    let error = renamed
        .move_to(
            "/sheet[1]/table[1]",
            Placement::inside("/sheet[3]").expect("placement"),
        )
        .expect_err("duplicate name");
    assert_eq!(error.code(), Code::InvalidValue);
    let swapped = renamed
        .edit(|tx| tx.swap("/sheet[1]/table[1]", "/sheet[3]/table[1]"))
        .expect("same-named tables");
    let reopened = reopen(swapped.file());
    assert_eq!(
        prop(&reopened, "/sheet[1]", "tableCount").as_deref(),
        Some("3")
    );
    for path in ["/sheet[1]/table[1]", "/sheet[3]/table[1]"] {
        assert_eq!(prop(&reopened, path, "name").as_deref(), Some("Table 1"));
    }
    // The other's tables moved with it: `B` and `C` stay in sheet 1, and
    // the swapped tables carry their cells.
    assert_eq!(
        prop(&reopened, "/sheet[1]/table[2]", "name").as_deref(),
        Some("B")
    );
    let restored = swapped
        .patch()
        .inverse()
        .apply(swapped.file())
        .expect("inverse");
    assert_eq!(restored.to_bytes().unwrap(), renamed.to_bytes().unwrap());
    // A third table of the name in the destination sheet is refused.
    let error = renamed
        .set(
            "/sheet[1]/table[2]",
            props! { litchi_ops::Key::wire("name") => "Z" },
        )
        .and_then(|file| file.swap("/sheet[1]/table[2]", "/sheet[3]/table[1]"))
        .map(|_| ())
        .expect_err("third name");
    assert_eq!(error.code(), Code::InvalidValue);
}

/// What a Numbers swap refuses, typed and without touching the snapshot.
#[test]
fn swap_refusals_are_typed() {
    let file = three_sheets()
        .set(
            "/sheet[1]/table[1]/A1",
            props! { litchi_ops::Key::wire("value") => 1_i64 },
        )
        .and_then(|file| {
            file.set(
                "/sheet[1]/table[1]/A2",
                props! { litchi_ops::Key::wire("value") => 2_i64 },
            )
        })
        .expect("values");
    let source = file.to_bytes().unwrap();
    for (left, right, code) in [
        ("/sheet[1]", "/sheet[1]/table[1]", Code::InvalidArgument),
        (
            "/sheet[1]/table[1]/row[1]",
            "/sheet[1]/table[1]/row[2]",
            Code::UnsupportedCapability,
        ),
        (
            "/sheet[1]/table[1]/col[1]",
            "/sheet[1]/table[1]/col[2]",
            Code::UnsupportedCapability,
        ),
        (
            "/sheet[1]/table[1]/A1",
            "/sheet[1]/table[1]/A2",
            Code::UnsupportedCapability,
        ),
        ("/sheet[1]", "/sheet[9]", Code::PathNotFound),
    ] {
        let error = file.swap(left, right).expect_err(left);
        assert_eq!(error.code(), code, "{left} {right}: {error}");
    }
    // An atomic batch whose second item fails publishes neither.
    let error = file
        .edit(|tx| {
            tx.swap("/sheet[1]", "/sheet[2]")?;
            tx.swap("/sheet[1]", "/sheet[9]")
        })
        .expect_err("second swap");
    assert_eq!(error.code(), Code::PathNotFound);
    assert_eq!(file.to_bytes().unwrap(), source);
}

#[test]
fn text_view_range_selects_a_numbers_worksheet() {
    let file = read("chart-font-size-two-sheet.numbers");
    let workbook = file.workbook().expect("Numbers workbook view");
    let names = workbook.worksheet_names().expect("Numbers worksheet names");
    assert!(names.len() >= 2, "the fixture has multiple worksheets");
    let name = names[1].clone();
    let range = SheetRange::new(name, CellRange::parse("A1:A1").expect("cell range")).unwrap();
    let options = Options::builder().range(range).build().unwrap();
    let selected = file
        .view_with(Mode::Text, &options)
        .expect("Numbers range view");
    assert!(!selected.contains("unsupported"), "{selected}");
    let columns = Options::builder()
        .columns([Column::from_letters("A").unwrap()])
        .build()
        .unwrap();
    file.view_with(Mode::Annotated, &columns)
        .expect("Numbers column view");
}

#[test]
fn structured_numbers_views_refuse_unprojected_selections() {
    let file = read("chart-font-size-two-sheet.numbers");
    let names = file
        .workbook()
        .expect("Numbers workbook view")
        .worksheet_names()
        .expect("Numbers worksheet names");
    assert!(names.len() >= 2, "the fixture has multiple worksheets");
    let range = Options::builder()
        .range(
            SheetRange::new(
                names[1].clone(),
                CellRange::parse("A1:A1").expect("cell range"),
            )
            .expect("sheet range"),
        )
        .build()
        .unwrap();
    let columns = Options::builder()
        .columns([Column::from_letters("A").unwrap()])
        .build()
        .unwrap();

    for mode in [Mode::Text, Mode::Annotated] {
        for options in [&range, &columns] {
            let error = file
                .view_json_with(mode, options)
                .expect_err("Numbers JSON cannot silently ignore a selection");
            assert_eq!(error.code(), Code::UnsupportedCapability, "{mode:?}");
        }
    }
}

#[test]
fn imports_typed_csv_into_one_table_and_reverses_the_commit() {
    use litchi_ops::capabilities::Verb;
    use litchi_ops::import::Options as Import;
    let file = create(FileFormat::Numbers).unwrap();
    assert!(file.capabilities().verb(Verb::Import).is_supported());
    assert!(!file.capabilities().verb(Verb::Evaluate).is_supported());
    let original = file.to_bytes().unwrap();
    let csv = b"\"City, State\",count,active,joined\r\nParis,-2.5,true,2001-01-01T00:01:00\r\n";
    let path = "/sheet[1]/table[1]/B2";
    let commit = file.import(path, csv, &Import::csv().header(true)).unwrap();
    let summary = commit.value();
    assert_eq!(
        (
            summary.cells(),
            summary.numbers(),
            summary.booleans(),
            summary.dates()
        ),
        (8, 1, 1, 1)
    );
    assert_eq!(
        (summary.sheet(), summary.row(), summary.column()),
        (0, 1, 1)
    );
    let next = reopen(commit.file());
    assert_eq!(prop(&next, path, "value").as_deref(), Some("City, State"));
    for (address, kind) in [("C3", "number"), ("D3", "boolean"), ("E3", "date")] {
        assert_eq!(
            prop(&next, &format!("/sheet[1]/table[1]/{address}"), "type").as_deref(),
            Some(kind)
        );
    }
    assert_eq!(
        prop(&next, "/sheet[1]/table[1]/E3", "value").as_deref(),
        Some("60")
    );
    let unchanged = next.import(path, csv, &Import::csv().header(true)).unwrap();
    assert!(unchanged.patch().is_noop());
    assert_eq!(
        unchanged.file().to_bytes().unwrap(),
        next.to_bytes().unwrap()
    );
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&next)
            .unwrap()
            .to_bytes()
            .unwrap(),
        original
    );
}

#[test]
fn csv_batch_and_transaction_validate_the_target_before_publication() {
    use litchi_ops::import::Options as Import;
    let file = create(FileFormat::Numbers).unwrap();
    let before = file.to_bytes().unwrap();
    let table = "/sheet[1]/table[1]";
    assert!(
        file.import(table, b"", &Import::csv())
            .unwrap()
            .patch()
            .is_noop()
    );
    for (path, source, code) in [
        ("/sheet[1]", "", Code::InvalidArgument),
        (table, "\"unclosed", Code::InvalidInput),
        ("/sheet[1]/table[1]/E10", "a,b", Code::OutOfRange),
    ] {
        assert_eq!(
            file.import(path, source.as_bytes(), &Import::csv())
                .unwrap_err()
                .code(),
            code
        );
    }
    let items = litchi_ops::batch::from_bytes(
        br#"[
        {"command":"import","path":"/sheet[1]/table[1]","text":"name,value\nalpha,20"},
        {"command":"import","path":"/sheet[1]/table[1]/B2","text":"=1+2"}
    ]"#,
        &Default::default(),
    )
    .unwrap();
    let batch = file.batch(&items, BatchMode::Atomic).unwrap();
    let tx = file
        .edit(|edit| {
            edit.import(table, b"name\tvalue\nalpha\t20", &Import::tsv())?;
            edit.import("/sheet[1]/table[1]/B2", b"=1+2", &Import::csv())?;
            Ok(())
        })
        .unwrap();
    assert_eq!(
        batch.file().to_bytes().unwrap(),
        tx.file().to_bytes().unwrap()
    );
    assert_eq!(
        prop(&reopen(batch.file()), "/sheet[1]/table[1]/B2", "type").as_deref(),
        Some("text")
    );
    let mut broken = items.clone();
    broken[1].text = Some("\"unclosed".into());
    assert_eq!(
        file.batch(&broken, BatchMode::Atomic).unwrap_err().code(),
        Code::InvalidInput
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn formula_import_consumes_exactly_one_prefix() {
    use litchi_ops::import::Options as Import;
    let path = "/sheet[1]/table[1]/B2";
    let file = create(FileFormat::Numbers).unwrap();
    let before = file.to_bytes().unwrap();
    for text in ["==1+2", "= =1+2", "==", "="] {
        let direct = file
            .set(path, props! { litchi_ops::Key::wire("formula") => text })
            .unwrap_err();
        let error = file
            .import(path, text.as_bytes(), &Import::csv().formulas(true))
            .unwrap_err();
        assert_eq!(error.code(), direct.code(), "{text}");
        let literal = file.import(path, text.as_bytes(), &Import::csv()).unwrap();
        assert_eq!(
            prop(&reopen(literal.file()), path, "value").as_deref(),
            Some(text)
        );
    }
    let valid = file
        .import(path, b"=1+2", &Import::csv().formulas(true))
        .unwrap();
    assert_eq!(
        prop(&reopen(valid.file()), path, "type").as_deref(),
        Some("formula")
    );
    assert_eq!(file.to_bytes().unwrap(), before);
}

#[test]
fn import_reopen_preserves_formula_work_limit_and_original_workbook() {
    use litchi_numbers::table::cells::{Error as CellError, LimitKind as CellLimit};
    use litchi_ops::format::iwork::LeafError;
    use litchi_ops::import::Options as Import;
    let mut file = create(FileFormat::Numbers).unwrap();
    for _ in 0..2 {
        file = file
            .add(
                "/sheet[1]",
                NewNode::wire("table")
                    .prop(litchi_ops::Key::wire("rowCount"), 1000)
                    .prop(litchi_ops::Key::wire("columnCount"), 100),
            )
            .unwrap()
            .file;
    }
    let csv = |offset: usize| {
        (0..650)
            .map(|row| {
                (1..=100)
                    .map(|col| (offset + row * 100 + col).to_string())
                    .collect::<Vec<_>>()
                    .join(",")
            })
            .collect::<Vec<_>>()
            .join("\n")
    };
    let first = file
        .import("/sheet[1]/table[2]", csv(0).as_bytes(), &Import::csv())
        .unwrap()
        .into_file();
    let before = first.to_bytes().unwrap();
    let err = first
        .import(
            "/sheet[1]/table[3]",
            csv(100_000).as_bytes(),
            &Import::csv(),
        )
        .unwrap_err();
    assert_eq!(err.code(), Code::LimitExceeded);
    assert!(
        matches!(err.leaf(),Source::Iwork(LeafError::NumbersCells(CellError::Limit {
        kind: CellLimit::FormulaWork, observed, maximum, ..
    })) if observed > maximum && *maximum == 16_000_000)
    );
    assert_eq!(first.to_bytes().unwrap(), before);
}

fn csv_import(file: &File, data: &str) -> File {
    let options = litchi_ops::import::Options::csv().formulas(true);
    let commit = file
        .import("/sheet[1]/table[1]", data.as_bytes(), &options)
        .unwrap();
    let next = reopen(commit.file());
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(&next)
            .unwrap()
            .to_bytes()
            .unwrap(),
        file.to_bytes().unwrap()
    );
    let repeat = next
        .import("/sheet[1]/table[1]", data.as_bytes(), &options)
        .unwrap();
    assert!(repeat.patch().is_noop(), "repeated import changed {data}");
    assert_eq!(next.to_bytes().unwrap(), repeat.file().to_bytes().unwrap());
    next
}

fn cached_number(table: &litchi_numbers::Table, row: u32, col: u32) -> f64 {
    let cache = table.formula_cache(litchi_numbers::At::new(row, col));
    let Some(litchi_numbers::table::FormulaCachedValue::Number(number)) = cache else {
        panic!("missing numeric cache at {row}, {col}: {cache:?}")
    };
    number.get()
}

#[test]
fn mixed_rows_skip_unchanged_formula_slots_and_refresh_dependents() {
    let file = create(FileFormat::Numbers).unwrap();
    let first = csv_import(&file, "1,=1+1");
    for replacement in ["2", "text", "", "0.3", "-0"] {
        let updated = csv_import(&first, &format!("{replacement},=1+1"));
        let native = leaf(&updated);
        let table = native.table(0usize, 0usize).unwrap().unwrap();
        let scalar = table
            .get(litchi_numbers::At::new(0, 0))
            .map(|v| v.as_text())
            .unwrap_or_default();
        assert_eq!(scalar, replacement);
        assert_eq!(cached_number(table, 0, 1), 2.0);
    }
    let first = csv_import(&file, "1,=A1+1,=B1+1");
    let next = csv_import(&first, "2,=A1+1,=B1+1");
    let native = leaf(&next);
    let table = native.table(0usize, 0usize).unwrap().unwrap();
    assert_eq!(cached_number(table, 0, 1), 3.0);
    assert_eq!(cached_number(table, 0, 2), 4.0);
    let replaced = csv_import(&csv_import(&file, "=1"), "=2");
    assert_eq!(
        cached_number(
            leaf(&replaced).table(0usize, 0usize).unwrap().unwrap(),
            0,
            0
        ),
        2.0
    );
}

#[test]
fn formula_work_refusals_report_the_planner_limit() {
    use litchi_numbers::table::cells::{Error as CellError, LimitKind as CellLimit};
    let limits = litchi_numbers::SemanticLimits::builder()
        .max_formula_render_work(1)
        .unwrap()
        .build()
        .unwrap();
    let options = litchi_ops::OpenOptions::new()
        .numbers_options(litchi_numbers::OpenOptions::new().semantic_limits(limits));
    let file = litchi_ops::open_bytes_with(
        create(FileFormat::Numbers).unwrap().to_bytes().unwrap(),
        &options,
    )
    .unwrap();
    let path = "/sheet[1]/table[1]/A1";
    for err in [
        file.import(
            path,
            b"=1+2",
            &litchi_ops::import::Options::csv().formulas(true),
        )
        .unwrap_err(),
        file.set(path, props! {litchi_ops::Key::wire("formula")=>"=1+2"})
            .unwrap_err(),
    ] {
        assert!(matches!(
            err.leaf(),
            Source::Iwork(litchi_ops::format::iwork::LeafError::NumbersCells(
                CellError::Limit {
                    kind: CellLimit::FormulaWork,
                    observed: 2,
                    maximum: 1,
                    ..
                }
            ))
        ));
    }
}

proptest::proptest! {
    #![proptest_config(proptest::test_runner::Config { cases: 16, failure_persistence: None, ..Default::default() })]
    #[test]
    fn csv_grids_round_trip_after_random_edits(rows in proptest::collection::vec(
        ((0usize..6,1u8..20,0usize..3,1u8..6),(0usize..6,1u8..20,0usize..3,1u8..6)), 1..5)) {
        let decimals=["9007199254740992","-0.5","0.01","123.25","1000000000","-0"];
        let texts=["pear","雪","count, total"];
        let mut file=create(FileFormat::Numbers).unwrap();
        for pass in 0..2 {
            let grid=rows.iter().map(|(a,b)|if pass==0{*a}else{*b}).collect::<Vec<_>>();
            let input=grid.iter().enumerate().map(|(i,&(d,n,t,k))|
                format!("{},{n},\"{}\",=B{}+{k},=D{}+1",decimals[d],texts[t],i+1,i+1)
            ).collect::<Vec<_>>().join("\n");
            file=csv_import(&file,&input);
            let native=leaf(&file);
            let table=native.table(0usize,0usize).unwrap().unwrap();
            for (i,&(d,n,t,k)) in grid.iter().enumerate() {
                let row=i as u32;
                let expected=[decimals[d].to_owned(),n.to_string(),texts[t].to_owned(),format!("=(B{}+{k})",i+1),format!("=(D{}+1)",i+1)];
                for (column,text) in expected.iter().enumerate(){
                    let actual=table.get(litchi_numbers::At::new(row,column as u32)).unwrap().as_text();
                    proptest::prop_assert_eq!(&actual,text);
                }
                proptest::prop_assert_eq!(cached_number(table,row,3),f64::from(n+k));
                proptest::prop_assert_eq!(cached_number(table,row,4),f64::from(n+k+1));
            }
        }
    }
}

fn unsupported_dependency(
    error: litchi_ops::Error,
    expected: litchi_numbers::table::cells::DependencyKind,
) {
    use litchi_numbers::table::cells::{Error as CellError, Refusal};
    assert_eq!(error.code(), Code::UnsupportedCapability, "{error:?}");
    assert!(
        matches!(error.leaf(),
            Source::Iwork(litchi_ops::format::iwork::LeafError::NumbersCells(
                CellError::Refused(Refusal::UnsupportedDependency{kind,..})
            )) if *kind==expected
        ),
        "{error:?}"
    );
}

fn extended_table(rows: i64, columns: i64) -> File {
    create(FileFormat::Numbers)
        .unwrap()
        .add(
            "/sheet[1]",
            NewNode::wire("table")
                .prop(litchi_ops::Key::wire("name"), "Target")
                .prop(litchi_ops::Key::wire("rowCount"), rows)
                .prop(litchi_ops::Key::wire("columnCount"), columns),
        )
        .unwrap()
        .file
}

#[test]
fn sparse_formula_tiles_refuse_before_publishing_any_cell() {
    use litchi_numbers::table::cells::DependencyKind::CellStorage;
    let options = litchi_ops::import::Options::csv().formulas(true);
    let file = extended_table(257, 1);
    let before = file.to_bytes().unwrap();
    let last = "/sheet[1]/table[2]/A257";
    unsupported_dependency(file.import(last, b"=1", &options).unwrap_err(), CellStorage);
    let data = "1\n".repeat(256) + "=SUM(A1:A256)";
    unsupported_dependency(
        file.import("/sheet[1]/table[2]", data.as_bytes(), &options)
            .unwrap_err(),
        CellStorage,
    );
    assert_eq!(file.to_bytes().unwrap(), before);
    let materialized = file.import(last, b"1", &options).unwrap();
    for (source, row) in [(&file, 256), (materialized.file(), 257)] {
        let result = source
            .import(&format!("/sheet[1]/table[2]/A{row}")[..], b"=1", &options)
            .unwrap();
        let reopened = reopen(result.file());
        assert_eq!(
            cached_number(
                leaf(&reopened).table(0usize, 1usize).unwrap().unwrap(),
                row - 1,
                0
            ),
            1.
        );
    }
}

#[test]
fn constant_formulas_span_new_dependency_tiles() {
    let options = litchi_ops::import::Options::csv().formulas(true);
    for count in [512, 513] {
        let source = extended_table(1, count);
        let data = vec!["=1"; count as usize].join(",");
        let result = source
            .import("/sheet[1]/table[2]", data.as_bytes(), &options)
            .unwrap();
        let opened = reopen(result.file());
        let package = leaf(&opened);
        let table = package.table(0usize, 1usize).unwrap().unwrap();
        for col in 0..count as u32 {
            assert_eq!(cached_number(table, 0, col), 1.);
        }
        assert_eq!(
            result
                .patch()
                .inverse()
                .apply(&opened)
                .unwrap()
                .to_bytes()
                .unwrap(),
            source.to_bytes().unwrap()
        );
    }
}

#[test]
fn multi_range_formula_replacement_and_dependent_refresh() {
    let source = create(FileFormat::Numbers).unwrap();
    let first = csv_import(&source, "1,2,=SUM(A1:A2)+SUM(B1:B2)");
    let next = csv_import(&first, "2,2,=SUM(A1:A2)+SUM(B1:B2)");
    assert_eq!(
        cached_number(leaf(&next).table(0usize, 0usize).unwrap().unwrap(), 0, 2),
        4.
    );
    let mut ranges = Vec::new();
    for a in 1..=10 {
        for b in a..=10 {
            for col in 'A'..='D' {
                ranges.push(format!("{col}{a}:{col}{b}"));
            }
        }
    }
    let options = litchi_ops::import::Options::csv().formulas(true);
    for n in 2..=ranges.len() {
        let mut file = source.clone();
        for k in [0, 1] {
            let data = format!("\"=SUM({})+{k}\"", ranges[..n].join(","));
            let result = file
                .import("/sheet[1]/table[1]/E1", data.as_bytes(), &options)
                .unwrap();
            file = reopen(result.file());
            assert_eq!(
                cached_number(leaf(&file).table(0usize, 0usize).unwrap().unwrap(), 0, 4),
                f64::from(k)
            );
        }
    }
}

#[test]
fn range_mirrors_survive_overlaps_duplicate_ranges_and_replacements() {
    let source = create(FileFormat::Numbers).unwrap();
    for (formula, expected) in [
        ("=SUM(A1:A2,A2:A3)", 9),
        ("=SUM(A1:A2,A3:A4)", 7),
        ("=SUM(A1:A2,B1:B2)", 13),
        ("=SUM(A1:A2,A1:A2)", 8),
        ("=SUM(A1:A2,A1)", 6),
        ("=SUM(A1:A2)+SUM(B1:B2)", 13),
        ("=SUM(A1:A2)", 4),
        ("=SUM(A1,B1)", 6),
        ("=SUM(A1:A2,B1:B2)+SUM(A1:A2,B1:B2)", 26),
    ] {
        let mut file = source.clone();
        for (first, suffix) in [(1, ""), (2, ""), (2, "+1")] {
            let csv = format!("{first},4,\"{formula}{suffix}\"\n2,5\n3,6");
            file = csv_import(&file, &csv);
        }
        let package = leaf(&file);
        assert_eq!(
            cached_number(package.table(0usize, 0usize).unwrap().unwrap(), 0, 2),
            f64::from(expected + 1),
            "{formula}"
        );
    }
}

#[test]
fn formula_import_and_refresh_keep_large_decimal_values() {
    let blank = create(FileFormat::Numbers).unwrap();
    let a = "/sheet[1]/table[1]/A1";
    let b = "/sheet[1]/table[1]/B1";
    for (expr, expected) in [
        ("=1000000000000000+1/4", 1_000_000_000_000_000.0 + 0.25),
        ("=1000000000000000+2/4", 1000000000000000.5),
        ("=1000000000000000+3/4", 1_000_000_000_000_000.0 + 0.75),
        ("=1000000000000+1/512", 1_000_000_000_000.0 + 1.0 / 512.0),
        ("=1000000000000000100", 1_000_000_000_000_000_100.0),
        ("=123456789012345+1/8", 123_456_789_012_345.0 + 0.125),
        ("=123456789012345+1/4", 123456789012345.25),
        ("=987654312098761/8", 987654312098761.0 / 8.0),
        ("=10000000000000+1/16", 10_000_000_000_000.0 + 0.0625),
        ("=1000000000000000+25%", 1_000_000_000_000_000.0 + 0.25),
        ("=1000000000000000+0.25", 1_000_000_000_000_000.0 + 0.25),
        ("=123456789012345.13", 123_456_789_012_345.0 + 0.125),
        ("=1000000000000000.3", 1_000_000_000_000_000.0 + 0.25),
    ] {
        let setter = blank
            .set(a, props! {litchi_ops::Key::wire("formula")=>expr})
            .unwrap();
        for file in [csv_import(&blank, expr), reopen(&setter)] {
            if !expr.contains(['+', '/']) {
                assert_eq!(prop(&file, a, "formula").as_deref(), Some(expr));
            }
            let pkg = leaf(&file);
            assert_eq!(
                cached_number(pkg.table(0usize, 0usize).unwrap().unwrap(), 0, 0),
                expected,
                "{expr}"
            );
        }
    }
    let source = csv_import(&blank, "=1000000000000000+B1/4");
    for i in 1..=4 {
        let setter = source
            .set(b, props! {litchi_ops::Key::wire("value")=>i})
            .unwrap();
        let data = source
            .import(
                b,
                i.to_string().as_bytes(),
                &litchi_ops::import::Options::csv(),
            )
            .unwrap();
        assert!(setter.to_bytes().unwrap() == data.file().to_bytes().unwrap());
        let fraction = f64::from(i) / 4.0;
        for file in [&setter, data.file()] {
            let pkg = leaf(file);
            assert_eq!(
                cached_number(pkg.table(0usize, 0usize).unwrap().unwrap(), 0, 0),
                1000000000000000.0 + fraction
            );
        }
    }
}

#[test]
fn distinct_formulas_pay_for_each_list_entry() {
    let blank = create(FileFormat::Numbers).unwrap();
    for n in [8, 9, 10] {
        let data = (1..=n)
            .map(|i| format!("={i}"))
            .collect::<Vec<_>>()
            .join("\n");
        let file = csv_import(&blank, &data);
        let pkg = leaf(&file);
        let table = pkg.table(0usize, 0usize).unwrap().unwrap();
        for row in 0..n {
            assert_eq!(cached_number(table, row, 0), f64::from(row + 1));
        }
    }
}

#[test]
fn randomized_csv_formula_replacements_preserve_every_dependent_cache() {
    let blank = create(FileFormat::Numbers).unwrap();
    let mut seed = 3106203713891_u64;
    let mut random = |n: usize| {
        seed ^= seed << 13;
        seed ^= seed >> 7;
        seed ^= seed << 17;
        seed as usize % n
    };
    for _ in 0..450 {
        let mut file = blank.clone();
        let rows = random(8) + 1;
        let columns = random(3) + 1;
        let mut grid = (0..rows * columns).map(|_| random(8)).collect::<Vec<_>>();
        for pass in 0..4 {
            let mut expected = Vec::new();
            let csv=grid.chunks(columns).enumerate().map(|(row,values)|{
                let address=row+1;
                let a=pass+address;
                let b=a+1;
                let mut fields=vec![a.to_string(), b.to_string()];
                for (column,&value) in values.iter().enumerate(){
                    let (formula,amount)=match value{
                        0=>{fields.push("1".to_owned());continue;},
                        1=>("1".to_owned(),1),
                        2=>(format!("A{address}+1"),a+1),
                        3=>(format!("A{address}+B{address}"),a+b),
                        4=>(format!("SUM(A{address}:B{address})"),a+b),
                        5=>(format!("SUM(A{address}:A{address},B{address}:B{address})"),a+b),
                        6=>(format!("SUM(A{address}:B{address})+A{address}"),2*a+b),
                        _=>(format!("SUM(A{address}:B{address},B{address}:B{address},A{address}:A{address},A{address}:B{address})"),3*(a+b)),
                    };
                    fields.push(format!("\"={formula}\""));
                    expected.push((row as u32,column as u32+2,amount));
                }
                fields.join(",")
            }).collect::<Vec<_>>().join("\n");
            file = csv_import(&file, &csv);
            let package = leaf(&file);
            let table = package.table(0usize, 0usize).unwrap().unwrap();
            for (row, column, amount) in expected {
                assert_eq!(cached_number(table, row, column), amount as f64, "{csv}");
            }
            for value in &mut grid {
                if random(3) == 0 {
                    *value = 1 + random(7);
                }
            }
        }
    }
}

#[test]
fn formula_writes_refuse_literals_that_would_change_the_requested_number() {
    let source = read("formula-budget-native.numbers");
    let original = source.to_bytes().unwrap();
    let target = "/sheet[1]/table[1]/C3";
    for expr in [
        "=1000000000000000101",
        "=9007199254740993",
        "=SUM(B3,0.10000000000000001)",
        "=1e-400+1",
    ] {
        let direct = source
            .set(target, props! {litchi_ops::Key::wire("formula")=>expr})
            .unwrap_err();
        let cached = source
            .set(
                target,
                props! {
                    litchi_ops::Key::wire("formula") => expr,
                    litchi_ops::Key::wire("cachedValue") => 42
                },
            )
            .unwrap_err();
        assert_eq!(direct.code(), Code::InvalidValue, "{expr}");
        assert_eq!(cached.code(), direct.code(), "{expr}");
    }
    assert!(source.to_bytes().unwrap() == original);
}

#[test]
fn numbers_csv_refuses_rounding_before_mutating_the_table() {
    use litchi_ops::import::Options;
    let blank = create(FileFormat::Numbers).unwrap();
    let table = "/sheet[1]/table[1]";
    let before = blank.to_bytes().unwrap();
    let opts = Options::csv().formulas(true);
    for token in [
        "9007199254740993",
        "-9007199254740993",
        "9007199254740995",
        "1e-400",
        "-1e-400",
        "0.10000000000000001",
        "-0.10000000000000001",
        "123456789012345.121",
        "1000000000000000129",
        "1000000000000000101",
        "1e400",
        "-1e400",
        "1e6144",
        "1e-6176",
        "-1e-6176",
        "9999999999999999999999999999999999e6111",
        "1.234567890123456789012345678901234",
        "9999999999999999999999999999999999",
        "1e-324",
        "4e-324",
        "0.33333333333333331",
        "1e-9999999999999999999999",
        "1e9999999999999999999999",
    ] {
        for csv in [format!("1,2\n3,\"{token}\""), format!("1,=A1+{token}")] {
            let err = blank.import(table, csv.as_bytes(), &opts).unwrap_err();
            assert_eq!(err.code(), Code::InvalidValue, "{csv}");
            assert_eq!(err.format(), Some(FileFormat::Numbers));
        }
        for text in [
            Options::csv().infer_numbers(false),
            Options::csv().header(true),
        ] {
            let imported = blank.import(table, token.as_bytes(), &text).unwrap();
            let file = reopen(imported.file());
            assert_eq!(
                prop(&file, "/sheet[1]/table[1]/A1", "type").as_deref(),
                Some("text")
            );
            assert_eq!(
                prop(&file, "/sheet[1]/table[1]/A1", "value").as_deref(),
                Some(token)
            );
        }
    }
    let long = format!("0.1{}1", "0".repeat(30000));
    assert_eq!(
        blank
            .import(table, long.as_bytes(), &opts)
            .unwrap_err()
            .code(),
        Code::InvalidValue
    );
    assert_eq!(blank.to_bytes().unwrap(), before);
}

#[test]
fn numbers_import_preserves_non_numeric_fields_and_quoted_formula_text() {
    let blank = create(FileFormat::Numbers).unwrap();
    let file = csv_import(&blank, "9007199254740993emu,1mm,1pc,1q,1e+");
    for (column, token) in ["9007199254740993emu", "1mm", "1pc", "1q", "1e+"]
        .iter()
        .enumerate()
    {
        let path = format!("/sheet[1]/table[1]/{}1", (b'A' + column as u8) as char);
        assert_eq!(prop(&file, &path, "value").as_deref(), Some(*token));
    }
    let file = csv_import(&blank, r#""=""9007199254740993""""#);
    assert_eq!(
        prop(&file, "/sheet[1]/table[1]/A1", "type").as_deref(),
        Some("formula")
    );
}

#[test]
fn csv_numeric_validation_is_atomic_in_batches_and_transactions() {
    use litchi_ops::import::Options;
    let blank = create(FileFormat::Numbers).unwrap();
    let path = "/sheet[1]/table[1]";
    let before = blank.to_bytes().unwrap();
    let err = blank
        .edit(|edit| {
            edit.import(path, b"item,1", &Options::csv())?;
            edit.import(path, b"9007199254740993,1", &Options::csv())?;
            Ok(())
        })
        .unwrap_err();
    assert_eq!(err.code(), Code::InvalidValue);
    let batch = litchi_ops::batch::from_bytes(
        br#"[
            {"command":"import","path":"/sheet[1]/table[1]","text":"item,1"},
            {"command":"import","path":"/sheet[1]/table[1]","text":"9007199254740993,1"}
        ]"#,
        &Default::default(),
    )
    .unwrap();
    assert_eq!(
        blank.batch(&batch, BatchMode::Atomic).unwrap_err().code(),
        Code::InvalidValue
    );
    assert_eq!(blank.to_bytes().unwrap(), before);
}

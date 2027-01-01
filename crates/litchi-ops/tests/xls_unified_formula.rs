//! Unified XLS formula writes and formula/cached-value reads through the
//! public [`File`] API, on both the retained positional owner and the eager
//! byte owner.
#![cfg(feature = "xls")]

use std::ops::Deref;

use litchi_core::Position;
use litchi_ops::{Code, File, OpenOptions, SourceMode, props};
use litchi_xls::cell_values::{FormulaCache, Reference, Selector, Storage, Value};

fn fixture() -> Vec<u8> {
    let mut builder = litchi_xls::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.write_number(data, 0, 0, 3.0).unwrap();
    builder.write_number(data, 0, 1, 4.0).unwrap();
    builder.write_string(data, 1, 0, "label").unwrap();
    builder.write_formula(data, 2, 0, "A1*2").unwrap();
    let package = builder.build().unwrap();
    // Give the authored formula a cached result, as a calculating
    // application would.
    let mut edit = package.edit().unwrap();
    edit.set_value(
        "Data",
        Reference::new(2, 0).unwrap(),
        Value::FormulaCache(FormulaCache::Number(6.0)),
    )
    .unwrap();
    edit.commit().unwrap().into_package().to_bytes().unwrap()
}

struct Owner {
    file: File,
    _guard: Option<tempfile::TempDir>,
}

impl Deref for Owner {
    type Target = File;

    fn deref(&self) -> &File {
        &self.file
    }
}

fn open_owner(bytes: &[u8], eager: bool) -> Owner {
    if eager {
        return Owner {
            file: litchi_ops::open_bytes_with(
                bytes.to_vec(),
                &OpenOptions::new().source_mode(SourceMode::Eager),
            )
            .unwrap(),
            _guard: None,
        };
    }
    let guard = tempfile::tempdir().unwrap();
    let path = guard.path().join("source.xls");
    std::fs::write(&path, bytes).unwrap();
    Owner {
        file: litchi_ops::open_with(&path, &OpenOptions::new().source_mode(SourceMode::Auto))
            .unwrap(),
        _guard: Some(guard),
    }
}

fn property(file: &File, path: &str, key: &str) -> Option<String> {
    file.get(path)
        .unwrap_or_else(|error| panic!("resolve {path}: {error}"))
        .view()
        .format()
        .unwrap()
        .find(|property| property.key() == key)
        .map(|property| property.value().to_string())
}

fn text(file: &File, path: &str) -> String {
    file.get(path)
        .unwrap()
        .view()
        .text()
        .unwrap()
        .map(std::borrow::Cow::into_owned)
        .unwrap_or_default()
}

fn native_cell(bytes: &[u8], row: u32, column: u32) -> Option<(Storage, u16)> {
    let snapshot = litchi_xls::Package::from_bytes(bytes)
        .and_then(|package| package.cell_values())
        .unwrap();
    snapshot
        .worksheet(Selector::Position(Position::new(0)))
        .unwrap()
        .unwrap()
        .cell(Reference::new(row, column).unwrap())
        .unwrap()
        .map(|cell| (cell.storage(), cell.style().get()))
}

#[test]
fn formula_and_cached_value_read_on_both_routes() {
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        assert_eq!(
            property(&owner, "/Data/A3", "formula").as_deref(),
            Some("A1*2")
        );
        assert_eq!(
            property(&owner, "/Data/A3", "cachedValue").as_deref(),
            Some("6")
        );
        assert_eq!(text(&owner, "/Data/A3"), "6");
        assert_eq!(property(&owner, "/Data/A1", "formula"), None);
        assert_eq!(property(&owner, "/Data/A1", "cachedValue"), None);
        // Query projections carry the same properties.
        let query = litchi_core::selector::Query::parse("cell[formula]")
            .unwrap()
            .with_scope(litchi_core::selector::Scope::Path(Box::new(
                litchi_core::selector::Path::parse("/Data").unwrap(),
            )));
        let matches: Vec<_> = owner
            .query(query)
            .unwrap()
            .map(|node| node.unwrap().path().to_string())
            .collect();
        assert_eq!(matches, ["/sheet[1]/A3"], "eager={eager}");
    }
}

#[test]
fn formulas_needing_workbook_tables_render_on_the_positional_route() {
    let bytes = std::fs::read(
        std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ole/xls/FormulaSheetRange.xls"),
    )
    .unwrap();
    let eager = open_owner(&bytes, true);
    let source = open_owner(&bytes, false);
    let expected = property(&eager, "/test/D11", "formula").expect("eager 3-D formula");
    assert!(expected.contains("Sheet2:Sheet5"), "{expected}");
    assert_eq!(property(&source, "/test/D11", "formula"), Some(expected));
    assert_eq!(
        property(&source, "/test/D11", "cachedValue"),
        property(&eager, "/test/D11", "cachedValue")
    );
}

#[test]
fn formulas_are_written_into_absent_and_scalar_cells() {
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let style = native_cell(&bytes, 0, 1).unwrap().1;
        let written = owner
            .set(
                "/Data/B2",
                props! { litchi_ops::Key::wire("formula") => "A1+B1" },
            )
            .unwrap()
            .set(
                "/Data/B1",
                props! { litchi_ops::Key::wire("formula") => "SUM(A1:A3)" },
            )
            .unwrap();
        assert_eq!(
            property(&written, "/Data/B2", "formula").as_deref(),
            Some("A1+B1")
        );
        assert_eq!(
            property(&written, "/Data/B1", "formula").as_deref(),
            Some("SUM(A1:A3)")
        );
        // An authored formula has no cached result until recalculation.
        assert_eq!(property(&written, "/Data/B1", "cachedValue"), None);
        assert_eq!(
            property(&written, "/Data/B1", "evaluated").as_deref(),
            Some("false")
        );
        assert_eq!(written.query("cell[evaluated=false]").unwrap().count(), 2);
        let published = written.to_bytes().unwrap();
        assert_eq!(
            native_cell(&published, 0, 1),
            Some((Storage::Formula, style))
        );
        let reopened = litchi_ops::open_bytes(published).unwrap();
        assert_eq!(
            property(&reopened, "/Data/B2", "formula").as_deref(),
            Some("A1+B1")
        );
        assert_eq!(text(&reopened, "/Data/A1"), "3");
        assert_eq!(owner.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn ranges_broadcast_one_formula_in_one_native_commit() {
    let owner = open_owner(&fixture(), true);
    let commit = owner
        .edit(|tx| {
            tx.set(
                "/Data/C1:D2",
                props! { litchi_ops::Key::wire("formula") => "1+1" },
            )
        })
        .unwrap();
    assert_eq!(commit.diagnostics().operations(), 1);
    for cell in ["C1", "C2", "D1", "D2"] {
        assert_eq!(
            property(commit.file(), &format!("/Data/{cell}"), "formula").as_deref(),
            Some("1+1"),
            "{cell}"
        );
    }
    assert_eq!(
        commit
            .patch()
            .inverse()
            .apply(commit.file())
            .unwrap()
            .to_bytes()
            .unwrap(),
        fixture()
    );
}

#[test]
fn invalid_and_unsupported_formula_writes_are_typed_and_atomic() {
    let bytes = fixture();
    let owner = open_owner(&bytes, true);
    let overflow = "9".repeat(400);
    let cases: [(&str, Code); 5] = [
        (&overflow, Code::InvalidValue),
        ("==A1", Code::InvalidValue),
        ("", Code::InvalidValue),
        ("Other!A1", Code::InvalidValue),
        ("SUM(", Code::InvalidValue),
    ];
    for (expression, code) in cases {
        let error = owner
            .set(
                "/Data/B3",
                props! { litchi_ops::Key::wire("formula") => expression },
            )
            .expect_err(expression);
        assert_eq!(error.code(), code, "{expression:?}: {error}");
    }
    let error = owner
        .set(
            "/Data/B3",
            litchi_ops::Props::from_props(props! { litchi_ops::Key::wire("formula") => "A1", litchi_ops::Key::wire("value") => 1 }).unwrap(),
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::InvalidArgument);
    let updated = owner
        .set(
            "/Data/A3",
            props! { litchi_ops::Key::wire("formula") => "A1*3" },
        )
        .unwrap();
    assert_eq!(
        property(&updated, "/Data/A3", "formula").as_deref(),
        Some("A1*3")
    );
    assert_eq!(owner.to_bytes().unwrap(), bytes);
}

#[test]
fn formula_writes_are_refused_on_signed_workbooks() {
    let mut ole = litchi_cfb::OleFile::open(
        std::io::Cursor::new(fixture()),
        litchi_cfb::OleFileLimits::default(),
    )
    .unwrap();
    let mut writer = litchi_cfb::OleWriter::new();
    for path in ole.list_streams() {
        let refs = path.iter().map(String::as_str).collect::<Vec<_>>();
        let data = ole.open_stream(&refs).unwrap();
        writer.create_stream(&refs, &data).unwrap();
    }
    writer
        .create_stream(&["_signatures"], b"synthetic")
        .unwrap();
    let mut signed = std::io::Cursor::new(Vec::new());
    writer.write_to(&mut signed).unwrap();
    let signed = litchi_ops::open_bytes(signed.into_inner()).unwrap();
    let error = signed
        .set(
            "/Data/B3",
            props! { litchi_ops::Key::wire("formula") => "A1" },
        )
        .unwrap_err();
    assert_eq!(error.code(), Code::DocumentProtected);
}

#[test]
fn formula_readback_keeps_explicit_biff_parentheses() {
    let mut builder = litchi_xls::Builder::new();
    let sheet = builder.add_worksheet("Data").unwrap();
    builder.write_formula(sheet, 0, 0, "+12345").unwrap();
    builder.write_formula(sheet, 1, 0, "+12345+1").unwrap();
    let mut bytes = builder.build().unwrap().to_bytes().unwrap();
    // Replace the unary plus after PtgInt with the one-byte PtgParen.
    for index in 3..bytes.len() {
        if bytes[index - 3..=index] == [0x1e, 0x39, 0x30, 0x12] {
            bytes[index] = 0x15;
        }
    }
    for eager in [false, true] {
        let file = open_owner(&bytes, eager);
        assert_eq!(
            property(&file, "/Data/A1", "formula").as_deref(),
            Some("(12345)")
        );
        assert_eq!(
            property(&file, "/Data/A2", "formula").as_deref(),
            Some("(12345)+1")
        );
    }
}

#[test]
fn formula_readback_preserves_grouping_and_quoted_text() {
    let owner = open_owner(&fixture(), true);
    for expression in [
        "1+(A1:B1)%",
        "1+(A1 B1)%",
        "IF(A1>0,(A1+1)*2,-(B1-1))",
        "IF(A1>0,(A1+1)%,A1-(B1-C1))",
        "SUM(A1:B2 B1:C3)",
        "SUM((A1,B1))",
        "(A1,B1)",
        "2^3^2",
        "2^(3^2)",
        "(A1+B1)*2",
        "A1/(B1*2)",
        "A1+B1*2",
        r#""(A1:B1)"&"x""#,
    ] {
        let written = owner
            .set(
                "/Data/B2",
                props! { litchi_ops::Key::wire("formula") => expression },
            )
            .unwrap();
        assert_eq!(
            property(&written, "/Data/B2", "formula").as_deref(),
            Some(expression)
        );
    }
}

#[test]
fn small_decimal_formula_dump_replays_without_exponents() {
    use litchi_ops::{BatchMode, Key, create};
    let blank = || create(litchi_core::FileFormat::Xls).unwrap();
    let formula = "A1*0.0000000001";
    let book = blank()
        .set("/Sheet1/A1", props! {Key::wire("value") => 5})
        .unwrap()
        .set("/Sheet1/B1", props! {Key::wire("formula") => formula})
        .unwrap();
    for eager in [false, true] {
        let file = open_owner(&book.to_bytes().unwrap(), eager);
        let dump = file.dump().unwrap();
        let replay = blank().batch(dump.items(), BatchMode::Atomic).unwrap();
        assert_eq!(
            property(&file, "/Sheet1/B1", "formula").as_deref(),
            Some(formula)
        );
        assert_eq!(
            property(replay.file(), "/Sheet1/B1", "formula").as_deref(),
            Some(formula)
        );
    }
}

#[test]
fn written_parentheses_keep_replayable_numeric_literals() {
    use litchi_ops::{BatchMode, Key, create};
    let blank = create(litchi_core::FileFormat::Xls).unwrap();
    for literal in ["0.0000000001", "70000.0"] {
        let formula = format!("+A1*{literal}");
        let file = blank
            .set(
                "/Sheet1/B1",
                props! {Key::wire("formula") => formula.as_str()},
            )
            .unwrap();
        let mut bytes = file.to_bytes().unwrap();
        // Replace the unary plus on A1 with PtgParen, keeping the record size.
        let start = bytes
            .windows(6)
            .position(|b| b == [0x44, 0, 0, 0, 0xc0, 0x12])
            .unwrap();
        bytes[start + 5] = 0x15;
        let file = open_owner(&bytes, true);
        let expected = format!("(A1)*{}", literal.trim_end_matches(".0"));
        assert_eq!(property(&file, "/Sheet1/B1", "formula"), Some(expected));
        blank
            .batch(file.dump().unwrap().items(), BatchMode::Atomic)
            .unwrap();
    }
}

#[test]
fn written_groups_and_numbers_replay_to_identical_tokens() {
    use litchi_ops::{BatchMode, Key, create};

    fn tokens(bytes: &[u8]) -> Vec<u8> {
        let package = litchi_xls::Package::from_bytes(bytes).unwrap();
        let sheet = package.reader_ref().unwrap().xls_worksheet(0).unwrap();
        sheet
            .get_cell(0, 3)
            .unwrap()
            .formula_bytes()
            .unwrap()
            .to_vec()
    }

    let blank = create(litchi_core::FileFormat::Xls).unwrap();
    let data = blank
        .set("/Sheet1/A1", props! {Key::wire("value") => 2})
        .unwrap()
        .set("/Sheet1/B1", props! {Key::wire("value") => 3})
        .unwrap();
    for (source, expected) in [
        ("A1*100000.0", "A1*100000"),
        ("ROUND((A1/1000000.0)*100,2)", "ROUND((A1/1000000)*100,2)"),
        ("A1*65536.0", "A1*65536"),
        ("A1*65535", "A1*65535"),
        ("(A1+B1)*2", "(A1+B1)*2"),
        ("(A1+1)*1.7E+308", "(A1+1)*1.7E+308"),
        ("(A1+B1)%", "(A1+B1)%"),
        ("A1-(B1-C1)", "A1-(B1-C1)"),
        ("2^(3^2)", "2^(3^2)"),
        ("SUM(100000,(A1+1)*2)", "SUM(100000,(A1+1)*2)"),
        ("(A1+1)*100000", "(A1+1)*100000"),
        ("((A1+B1))*2", "((A1+B1))*2"),
        ("SUM((A1,B1,C1))", "SUM((A1,B1,C1))"),
        ("SUM(((A1,B1),C1))", "SUM(((A1,B1),C1))"),
        ("SUM((A1,B1,C1,A2))", "SUM((A1,B1,C1,A2))"),
        ("(A1:B1)%", "(A1:B1)%"),
        ("(A1:B2 B2:C2)%", "(A1:B2 B2:C2)%"),
        ("(A1^2)%", "(A1^2)%"),
        ("-(A1^2)", "-(A1^2)"),
        ("(-A1)^2", "(-A1)^2"),
        ("-(A1%)", "-(A1%)"),
    ] {
        let bytes = data
            .set("/Sheet1/D1", props! {Key::wire("formula") => source})
            .unwrap()
            .to_bytes()
            .unwrap();
        for eager in [false, true] {
            let file = open_owner(&bytes, eager);
            assert_eq!(
                property(&file, "/Sheet1/D1", "formula").as_deref(),
                Some(expected)
            );
            let dump = file.dump().unwrap();
            let replay = blank.batch(dump.items(), BatchMode::Atomic).unwrap();
            assert_eq!(tokens(&bytes), tokens(&replay.file().to_bytes().unwrap()));
        }
    }
}

#[test]
fn setting_the_displayed_formula_keeps_the_cache_and_original_record() {
    let bytes = fixture();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let formula = property(&owner, "/Data/A3", "formula").unwrap();
        let props = || props! {litchi_ops::Key::wire("formula") => formula.as_str()};
        let once = owner.set("/Data/A3", props()).unwrap();
        let twice = once.set("/Data/A3", props()).unwrap();
        assert_eq!(twice.to_bytes().unwrap(), bytes);
        let range = twice.set("/Data/A3:A4", props()).unwrap();
        assert_eq!(
            property(&range, "/Data/A3", "cachedValue").as_deref(),
            Some("6")
        );
        assert_eq!(property(&range, "/Data/A4", "formula"), Some(formula));
    }
}

#[test]
fn zero_depth_sheet_counts_distinct_rows_including_uncalculated_formulas() {
    let bytes = litchi_ops::create(litchi_core::FileFormat::Xls)
        .unwrap()
        .set(
            "/Sheet1/C3:D5",
            props! {litchi_ops::Key::wire("formula") => "(A1+B1)*2"},
        )
        .unwrap()
        .to_bytes()
        .unwrap();
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let sheet = owner.get("/Sheet1").unwrap();
        let view = sheet.view_with(litchi_ops::node::ViewOptions::DEFAULT.depth(0));
        assert_eq!(view.child_count().unwrap(), Some(3));
        assert_eq!(view.children().count(), 0);
        assert_eq!(sheet.children().count(), 3);
        let column = owner.get("/Sheet1/col[C]").unwrap();
        assert_eq!(column.view().child_count().unwrap(), Some(3));
        assert_eq!(view.child_count().unwrap(), Some(3));
    }
}

/// `find` once in the file, replaced in place.
fn patched(mut bytes: Vec<u8>, find: &[u8], replace: &[u8]) -> Vec<u8> {
    let at: Vec<_> = bytes
        .windows(find.len())
        .enumerate()
        .filter(|(_, window)| *window == find)
        .map(|(at, _)| at)
        .collect();
    assert_eq!(at.len(), 1);
    bytes[at[0]..][..replace.len()].copy_from_slice(replace);
    bytes
}

#[test]
fn setting_the_formula_again_repairs_what_earlier_versions_wrote() {
    // `A1+B1` with its operands by value, and by reference, from which
    // Excel calculates `#VALUE!`.
    let by_value = [0x44, 0, 0, 0, 0xc0, 0x44, 0, 0, 1, 0xc0, 0x03];
    let by_reference = [0x24, 0, 0, 0, 0xc0, 0x24, 0, 0, 1, 0xc0, 0x03];
    let set = |file: &File, path: &str| {
        let props = props! {litchi_ops::Key::wire("formula") => "A1+B1"};
        let file = file.set(path, props).unwrap();
        file.to_bytes().unwrap().to_vec()
    };
    let current = set(
        &litchi_ops::create(litchi_core::FileFormat::Xls).unwrap(),
        "/Sheet1/C1",
    );
    let earlier = patched(current.clone(), &by_value, &by_reference);
    for path in ["/Sheet1/C1", "/Sheet1/C1:C1"] {
        let same = set(&litchi_ops::open_bytes(current.clone()).unwrap(), path);
        assert!(same == current, "{path}");
        let file = litchi_ops::open_bytes(earlier.clone()).unwrap();
        let repaired = set(&file, path);
        let find = |tokens: &[u8]| repaired.windows(tokens.len()).any(|w| w == tokens);
        assert!(find(&by_value) && !find(&by_reference), "{path}");
        // Another edit leaves the formula as it is.
        let props = props! {litchi_ops::Key::wire("value") => 1.0};
        let other = file.set("/Sheet1/E5", props).unwrap();
        let other = other.to_bytes().unwrap().to_vec();
        assert!(other.windows(by_reference.len()).any(|w| w == by_reference));
    }
}

#[test]
fn newer_functions_share_workbook_records_and_survive_reopen() {
    for eager in [false, true] {
        let source = fixture();
        let mut book = open_owner(&source, eager).file;
        for (cell, formula) in [
            ("D1", "SUMIFS(A1:A3,B1:B3,1)"),
            ("D2", "EOMONTH(A1,2)"),
            ("D3", "IFERROR(COUNTIFS(A1:A2,1),0)"),
            ("D4", "NETWORKDAYS(A1,B1)"),
            ("D5", r#"TEXTJOIN(",",TRUE,A1:B1)"#),
            ("D6", "XLOOKUP(1,A1:A2,B1:B2)"),
            ("D7", "SUMIFS(A1:A3,B1:B3,1)"),
            ("A3", "IFERROR(EOMONTH(A1,2),0)"),
        ] {
            let path = format!("/Data/{cell}");
            let changed = book
                .set(
                    path.as_str(),
                    props! {litchi_ops::Key::wire("formula")=>formula},
                )
                .unwrap();
            let bytes = changed.to_bytes().unwrap();
            let owner = open_owner(&bytes, eager);
            assert_eq!(property(&owner, &path, "formula").as_deref(), Some(formula));
            let same = owner
                .set(
                    path.as_str(),
                    props! {litchi_ops::Key::wire("formula")=>formula},
                )
                .unwrap();
            assert_eq!(same.to_bytes().unwrap(), bytes);
            book = changed;
        }
        let bytes = book.to_bytes().unwrap();
        for label in ["_xlfn.SUMIFS", "_xlfn.IFERROR", "EOMONTH"] {
            assert_eq!(
                bytes
                    .windows(label.len())
                    .filter(|&w| w == label.as_bytes())
                    .count(),
                1
            );
        }
    }
}

#[test]
fn formula_names_bind_by_scope_and_are_declared_before_replay() {
    use litchi_core::FileFormat;
    use litchi_ops::{BatchMode, Key, create};
    let mut builder = litchi_xls::Builder::new();
    builder.add_worksheet("Data").unwrap();
    builder.add_worksheet("Other Data").unwrap();
    let mut names = builder.build().unwrap().edit_sheet_features().unwrap();
    names.add_defined_name("BaseTax", "5", None).unwrap();
    names.add_defined_name("LocalTax", "20", Some(0)).unwrap();
    names.add_defined_name("LocalTax", "30", Some(1)).unwrap();
    let bytes = names.commit().unwrap().into_package().to_bytes().unwrap();
    let formula = "BaseTax+LocalTax+'Other Data'!LocalTax";
    for eager in [false, true] {
        let owner = open_owner(&bytes, eager);
        let changed = owner
            .set("/Data/B1", props! {Key::wire("formula")=>formula})
            .unwrap();
        assert_eq!(
            property(&changed, "/Data/B1", "formula").as_deref(),
            Some(formula)
        );
        let dump = changed.dump().unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            assert_eq!(
                property(replay.file(), "/Data/B1", "formula").as_deref(),
                Some(formula)
            );
        }
        let error = owner
            .set(
                "/Data/B1",
                props! {Key::wire("FoRmUlA")=>"Missing!UnboundName+1"},
            )
            .unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("FoRmUlA"));
        assert!(error.message().contains("UnboundName"));
        assert_eq!(owner.to_bytes().unwrap(), bytes);
    }
}

#[test]
fn array_members_keep_their_distinct_caches_in_the_dump() {
    use litchi_core::FileFormat;
    use litchi_ops::{BatchMode, create};
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/microsoft-office/excel/excel-formula-owners.xls");
    let file = litchi_ops::open(path).unwrap();
    for (at, owner) in [
        ("A4", "SEQUENCE(3,2,10,2)"),
        ("D4", "FILTER(Sheet1!A4:B7,Sheet1!A4:A7>=4)"),
    ] {
        assert_eq!(
            property(&file, &format!("/sheet[2]/{at}"), "formula").as_deref(),
            Some(owner)
        );
    }
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.warnings()
            .iter()
            .filter(|w| w.message().contains("what-if tables on /sheet[1]"))
            .count(),
        1
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let replay = create(FileFormat::Xls)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        for field in ["A4", "B4", "D4", "E5"] {
            let path = format!("/sheet[2]/{field}");
            assert_eq!(text(replay.file(), &path), text(&file, &path));
        }
    }
}

#[path = "xls_unified_formula/links.rs"]
mod links;

#[path = "xls_unified_formula/groups.rs"]
mod groups;

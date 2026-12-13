//! Defined names through the primary workbook transaction.

use std::path::PathBuf;

use litchi_core::sheet::WorkbookTrait as _;

use litchi_xlsb::Package;
use litchi_xlsb::cell_values::TransferLimits;
use litchi_xlsb::cell_values::structure::Patch;
use litchi_xlsb::formula::Range;
use litchi_xlsb::named_ranges::Entry;

fn fixture(name: &str) -> Package {
    let bytes = std::fs::read(
        PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../../test-data/ooxml/xlsb")
            .join(name),
    )
    .expect("XLSB fixture");
    Package::from_bytes(&bytes).unwrap()
}

fn entries(package: &Package) -> Vec<Entry> {
    package.workbook().unwrap().defined_name_entries().unwrap()
}

fn area(row_first: u32, row_last: u32, col_first: u32, col_last: u32) -> Range {
    Range::new(row_first, row_last, col_first, col_last).unwrap()
}

#[test]
fn a_name_is_added_to_a_workbook_without_an_externals_block() {
    let source = fixture("Simple.xlsb");
    assert!(entries(&source).is_empty());
    let sheet = source.workbook().unwrap().worksheet_names()[0].clone();
    let mut edit = source.edit().unwrap();
    edit.set_defined_name("Totals", None, 0, area(0, 4, 1, 1))
        .unwrap()
        .unwrap();
    let commit = edit.commit().unwrap();
    assert!(commit.diagnostics().changed());
    let (named, patch) = commit.into_parts();
    let names = entries(&named);
    assert_eq!(names.len(), 1);
    assert_eq!(names[0].name, "Totals");
    assert_eq!(names[0].scope, None);
    assert_eq!(
        names[0].formula.as_deref(),
        Some(format!("{sheet}!$B$1:$B$5").as_str())
    );

    // The durable patch replays and inverts exactly.
    let wire = patch.to_bytes(TransferLimits::DEFAULT).unwrap();
    let decoded = Patch::from_bytes(
        &wire,
        TransferLimits::DEFAULT,
        litchi_xlsb::raw::Limits::DEFAULT,
    )
    .unwrap();
    assert_eq!(
        source
            .apply(&decoded)
            .map(litchi_xlsb::cell_values::structure::Commit::into_package)
            .unwrap()
            .to_bytes()
            .unwrap(),
        named.to_bytes().unwrap()
    );
    let restored = named
        .apply(&patch.inverse())
        .map(litchi_xlsb::cell_values::structure::Commit::into_package)
        .unwrap();
    assert_eq!(restored.to_bytes().unwrap(), patch.before());
    assert_eq!(patch.before(), source.to_bytes().unwrap());
    assert!(entries(&restored).is_empty());
}

#[test]
fn existing_names_keep_their_records_and_new_names_append() {
    let source = fixture("bug66682.xlsb");
    let before = entries(&source);
    assert_eq!(before.len(), 2);
    // The hidden _xlfn record identifies a future function by both flags
    // and its #NAME? body. Replacing it with a range would change its kind.
    let mut edit = source.edit().unwrap();
    assert!(before[0].formula_binding);
    assert!(matches!(
        edit.set_defined_name(
            &before[0].name,
            before[0].scope.map(Into::into),
            0,
            area(9, 9, 2, 3)
        ),
        Err(litchi_xlsb::package::PackageError::Refused(_))
    ));
    assert!(!before[1].formula_binding);
    edit.set_defined_name(
        &before[1].name,
        before[1].scope.map(Into::into),
        0,
        area(9, 9, 2, 3),
    )
    .unwrap()
    .unwrap();
    edit.set_defined_name("Appended", None, 0, area(0, 0, 0, 0))
        .unwrap()
        .unwrap();
    let after = edit.commit().unwrap().into_package();
    let names = entries(&after);
    assert_eq!(names.len(), 3);
    assert_eq!(
        names[0], before[0],
        "the function marker survives unchanged"
    );
    assert_eq!(names[1].name, before[1].name);
    assert!(
        names[1]
            .formula
            .as_deref()
            .unwrap()
            .ends_with("!$C$10:$D$10")
    );
    assert_eq!(names[2].name, "Appended");
}

#[test]
fn deleting_an_unrelated_name_preserves_excel_formula_bindings_and_reserved_names() {
    use litchi_xlsb::raw::{Limits, Records, kind};

    fn name_records(book: &Package) -> Vec<Vec<u8>> {
        let part = book.opc_package().main_document_part().unwrap();
        Records::new(part.blob(), Limits::DEFAULT)
            .map(Result::unwrap)
            .filter(|record| record.kind() == kind::NAME)
            .map(|record| record.payload().to_vec())
            .collect()
    }

    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb"
    ))
    .unwrap();
    let original = entries(&source);
    assert_eq!(
        original.iter().map(|n| n.name.as_str()).collect::<Vec<_>>(),
        [
            "_xlfn._xlws.FILTER",
            "_xlfn.LET",
            "_xlfn.SEQUENCE",
            "_xlpm.x"
        ]
    );
    assert!(
        original
            .iter()
            .all(|n| n.formula_binding && n.hidden && n.formula.as_deref() == Some("#NAME?"))
    );

    let mut edit = source.edit().unwrap();
    for name in [
        "Discard",
        "_xlpm.rate",
        "_xlfn.CustomRate",
        "_xlnm.LocalRate",
    ] {
        edit.set_defined_name(name, None, 0, area(1, 1, 0, 0))
            .unwrap()
            .unwrap();
    }
    let named = edit.commit().unwrap().into_package();
    let mut expected = name_records(&named);
    assert_eq!(&expected[..original.len()], name_records(&source));
    expected.remove(original.len());
    let mut edit = named.edit().unwrap();
    edit.remove_defined_name("Discard", None).unwrap().unwrap();
    let bytes = edit.commit().unwrap().into_package().to_bytes().unwrap();
    let reopened = Package::from_bytes(&bytes).unwrap();
    assert_eq!(name_records(&reopened), expected);
    assert_eq!(&entries(&reopened)[..original.len()], original);
}

#[test]
fn scoped_names_removal_and_no_ops() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-form-controls.xlsb"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.set_defined_name("Local", Some(0.into()), 0, area(1, 2, 1, 2))
        .unwrap()
        .unwrap();
    edit.set_defined_name("Global", None, 0, area(0, 0, 0, 0))
        .unwrap()
        .unwrap();
    let named = edit.commit().unwrap().into_package();
    let names = entries(&named);
    assert_eq!(names[0].scope, Some(0));
    assert_eq!(names[1].scope, None);

    // Setting the same reference is an exact no-op.
    let mut edit = named.edit().unwrap();
    edit.set_defined_name("global", None, 0, area(0, 0, 0, 0))
        .unwrap()
        .unwrap();
    let commit = edit.commit().unwrap();
    assert!(!commit.diagnostics().changed());

    let mut edit = named.edit().unwrap();
    edit.remove_defined_name("Local", Some(0.into()))
        .unwrap()
        .unwrap();
    let earlier = edit.commit().unwrap().into_package();
    assert_eq!(entries(&earlier)[0].name, "Global");
    let mut edit = named.edit().unwrap();
    edit.remove_defined_name("Missing", None).unwrap().unwrap();
    edit.remove_defined_name("Global", None).unwrap().unwrap();
    let removed = edit.commit().unwrap().into_package();
    let names = entries(&removed);
    assert_eq!(names.len(), 1);
    assert_eq!(names[0].name, "Local");
}

#[test]
fn invalid_names_and_targets_are_refused_before_staging() {
    let source = Package::new().unwrap();
    let mut edit = source.edit().unwrap();
    for name in ["", "A1", "TRUE", "has space"] {
        assert!(
            edit.set_defined_name(name, None, 0, area(0, 0, 0, 0))
                .is_err(),
            "{name:?}"
        );
    }
    assert_eq!(
        edit.set_defined_name("Valid", None, "Missing", area(0, 0, 0, 0))
            .unwrap(),
        None
    );
    assert!(edit.commit().unwrap().patch().is_noop());
}

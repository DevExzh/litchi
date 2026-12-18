use std::path::PathBuf;

use litchi_numbers::{
    At, Error as PackageError, Package, Workbook, cell::Value, compatibility_tables_from_bytes,
};

fn fixture_path() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../test-data/iwork/numbers/basic.numbers")
}

fn iwork_fixture(application: &str, filename: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork")
        .join(application)
        .join(filename)
}

fn assert_expected_cells(package: &Package) -> Result<(), Box<dyn std::error::Error>> {
    let sheet = package
        .workbook_ref()
        .sheet(0)?
        .ok_or_else(|| std::io::Error::other("native Numbers fixture has no first sheet"))?;
    let table = sheet
        .at(0)?
        .ok_or_else(|| std::io::Error::other("native Numbers fixture has no first table"))?;
    assert_eq!(table.row_count(), 22);
    assert_eq!(table.column_count(), 7);

    let marker = table.get_a1("B2")?;
    assert!(
        matches!(
            marker,
        Some(Value::Text(text)) if text == "Litchi native Numbers fixture"
        ),
        "unexpected B2 value {marker:?}; stored cells: {:?}",
        table.iter_cells().collect::<Vec<_>>()
    );
    let numeric_value = table.get_a1("B3")?;
    let Some(Value::Number(number)) = numeric_value else {
        panic!(
            "unexpected B3 value {numeric_value:?}; stored cells: {:?}",
            table.iter_cells().collect::<Vec<_>>()
        );
    };
    assert!((number.get() - 42.0).abs() <= f64::EPSILON);
    Ok(())
}

#[test]
fn native_numbers_table_info_projection_opens_rooted_and_compatibility_paths()
-> Result<(), Box<dyn std::error::Error>> {
    let path = fixture_path();
    let package = Package::open(&path)?;
    assert_expected_cells(&package)?;

    let bytes = std::fs::read(path)?;
    let from_bytes = Package::from_bytes(&bytes)?;
    // The rooted reader reaches its table model through the strict private
    // TableInfo Buffa projection. The separate global-compatibility entry
    // must retain the same native table result without first constructing the
    // rooted package snapshot.
    assert_expected_cells(&from_bytes)?;
    assert_eq!(
        compatibility_tables_from_bytes(&bytes)?,
        from_bytes.extract_structured_tables()?
    );
    assert_eq!(
        from_bytes.workbook_ref().sheet_count(),
        package.workbook_ref().sheet_count()
    );
    Ok(())
}

#[test]
fn native_rejected_ranges_retain_the_input_alongside_working_formulas()
-> Result<(), Box<dyn std::error::Error>> {
    let path = iwork_fixture("numbers", "cross-table-errors.numbers");
    let bytes = std::fs::read(&path)?;
    let package = Package::from_bytes(&bytes)?;
    let workbook = Workbook::open(&path)?;
    for book in [package.workbook_ref(), &workbook] {
        let table = book.table(0, 0)?.unwrap();
        assert_eq!(table.name(), "Main");
        for (address, value) in [
            ("G2", Value::Error("SUM(B2:Other::B2)".into())),
            ("G3", Value::Error("SUM(B3:Other::B3)".into())),
            ("E2", Value::Formula("=Sheet 1::Other::B2".into())),
            ("F3", Value::Formula("=(B3+Sheet 1::Other::B3)".into())),
        ] {
            let cell = table.stored_cell(At::from_a1(address)?).unwrap();
            assert_eq!(cell.value(), &value);
            if matches!(value, Value::Error(_)) {
                assert!(cell.formula_result().is_none());
            }
        }
    }
    assert_eq!(
        compatibility_tables_from_bytes(&bytes)?,
        package.extract_structured_tables()?
    );
    Ok(())
}

#[test]
fn native_foreign_iwork_fixtures_are_typed_not_numbers() -> Result<(), Box<dyn std::error::Error>> {
    for path in [
        iwork_fixture("pages", "basic.pages"),
        iwork_fixture("keynote", "basic.key"),
    ] {
        let bytes = std::fs::read(&path)?;
        assert!(matches!(
            Package::from_bytes(&bytes),
            Err(PackageError::UnexpectedFormat { .. })
        ));
        assert!(matches!(
            compatibility_tables_from_bytes(&bytes),
            Err(PackageError::UnexpectedFormat { .. })
        ));
    }
    Ok(())
}

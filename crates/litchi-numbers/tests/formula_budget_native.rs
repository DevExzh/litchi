//! Native scalar and reference formulas remain readable under aggregate budgets.

use std::{error::Error, path::PathBuf};

use litchi_numbers::{Package, cell::Value, table::At, table::cells::Storage};

#[test]
fn native_scalar_and_reference_formulas_survive_bounded_readback() -> Result<(), Box<dyn Error>> {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers/formula-budget-native.numbers");
    let package = Package::open(path)?;
    for (address, expected) in [("C2", "=SUM(1,2)"), ("C3", "=SUM(B2,C2)")] {
        let state = package.table_cell("Sheet 1", "shared-model", At::from_a1(address)?)?;
        match state.storage() {
            Storage::Stored(Value::Formula(formula)) => assert_eq!(formula, expected),
            other => panic!("expected native formula at {address}, got {other:?}"),
        }
    }
    Ok(())
}

#[test]
fn native_nested_and_unicode_formulas_use_shared_arena() -> Result<(), Box<dyn Error>> {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers/formula-arena-native.numbers");
    let package = Package::open(path)?;
    for (address, expected) in [
        ("C2", "=(SUM(1,2)*2)"),
        ("C3", "=IF(TRUE,\"北京\",\"Café\")"),
    ] {
        let state = package.table_cell("Sheet 1", "shared-model", At::from_a1(address)?)?;
        match state.storage() {
            Storage::Stored(Value::Formula(formula)) => assert_eq!(formula, expected),
            other => panic!("expected native formula at {address}, got {other:?}"),
        }
    }
    Ok(())
}

#[test]
fn native_range_and_concatenation_formulas_use_shared_event_renderer() -> Result<(), Box<dyn Error>>
{
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers/formula-events-native.numbers");
    let package = Package::open(path)?;
    for (address, expected) in [
        ("C2", "=(SUM(1,2)*2)"),
        ("C3", "=IF(TRUE,\"北京\",\"Café\")"),
        ("B4", "=(\"Café\"&\"北京\")"),
        ("C4", "=SUM(B2:C2)"),
    ] {
        let state = package.table_cell("Sheet 1", "shared-model", At::from_a1(address)?)?;
        match state.storage() {
            Storage::Stored(Value::Formula(formula)) => assert_eq!(formula, expected),
            other => panic!("expected native formula at {address}, got {other:?}"),
        }
    }
    Ok(())
}

#[test]
fn native_nested_formula_survives_shared_envelope_preflight() -> Result<(), Box<dyn Error>> {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../test-data/iwork/numbers/formula-envelope-native.numbers");
    let package = Package::open(path)?;
    for (address, expected) in [
        ("B4", "=IF(AND((B2>0),(C2=6)),SUM(B2:C2),0)"),
        ("C2", "=(SUM(1,2)*2)"),
        ("C3", "=IF(TRUE,\"北京\",\"Café\")"),
        ("C4", "=SUM(B2:C2)"),
    ] {
        let state = package.table_cell("Sheet 1", "shared-model", At::from_a1(address)?)?;
        match state.storage() {
            Storage::Stored(Value::Formula(formula)) => assert_eq!(formula, expected),
            other => panic!("expected native formula at {address}, got {other:?}"),
        }
    }
    Ok(())
}

#[test]
fn string_results_stay_beside_the_formula() -> Result<(), Box<dyn Error>> {
    let package = Package::from_bytes(include_bytes!(
        "../../../test-data/iwork/numbers/formula-events-native.numbers"
    ))?;
    let table = package.sheets()[0].at(0)?.unwrap();
    for (address, text) in [("C3", "北京"), ("B4", "Café北京")] {
        let at = At::from_a1(address)?;
        assert!(matches!(table.get(at), Some(Value::Formula(_))));
        assert_eq!(
            table.formula_cache(at),
            Some(&litchi_numbers::table::FormulaCachedValue::Text(
                text.into()
            ))
        );
    }
    Ok(())
}

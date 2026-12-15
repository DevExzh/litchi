//! Generated Numbers compatibility cases. Compiling this file as a binary
//! against an older build emits its public behavior to stdout. Setting
//! LITCHI_NUMBERS_REFERENCE to that output adds a byte-for-byte comparison
//! to the integration test. Every run checks the original checksums and
//! typed contracts, even without a second build.

#![cfg(feature = "numbers")]

use std::io::Write;

use litchi_core::selector::CompareOp;
use litchi_numbers::{
    At, Package,
    cell::{
        Value,
        conditional_highlight::{Condition, Number, Rule, Style},
    },
    formula::Expression,
    table::{FormulaCachedValue, cells::Input},
};
use litchi_ops::{
    File, Key, props,
    value::{Scalar, Test, ValueType},
};

type Result<T = ()> = std::result::Result<T, Box<dyn std::error::Error>>;
const TABLE: &str = "/sheet[1]/table[1]";
const A: At = At::new(0, 0);
const B: At = At::new(0, 1);

fn bytes(package: &Package) -> Result<Vec<u8>> {
    let mut data = Vec::new();
    package.write_to(&mut data)?;
    Ok(data)
}

fn cache(package: &Package, at: At) -> Result<u64> {
    let table = package.table(0usize, 0usize)?.unwrap();
    let Some(FormulaCachedValue::Number(value)) = table.formula_cache(at) else {
        return Err(format!("missing numeric result at {at}").into());
    };
    Ok(value.get().to_bits())
}

// The original checksums cover the scalar lines. Validate the additional
// display lines separately while keeping those checksums and the comparison
// against archived generator output byte-for-byte intact.
#[cfg(test)]
fn scalar_text(file: &File) -> litchi_ops::Result<String> {
    let rendered = file.text()?;
    let File::Numbers(handle) = file else {
        panic!("expected Numbers")
    };
    let mut lines = rendered.split('\n');
    let mut original = Vec::new();
    for sheet in handle.numbers().unwrap().sheets() {
        if !sheet.name().is_empty() {
            original.push(lines.next().unwrap());
        }
        for table in sheet.tables() {
            if !table.name().is_empty() {
                original.push(lines.next().unwrap());
            }
            for cell in table.iter_cells().filter(|cell| !cell.value().is_empty()) {
                original.push(lines.next().unwrap());
                if matches!(cell.value(), Value::Date(_) | Value::Duration(_))
                    || cell.formula_cache().is_some()
                {
                    assert_eq!(lines.next(), Some(cell.display_text().as_ref()));
                }
            }
        }
    }
    assert_eq!(lines.next(), None);
    Ok(original.join("\n"))
}

#[cfg(not(test))]
fn scalar_text(file: &File) -> litchi_ops::Result<String> {
    file.text()
}

fn input_workbook(input: Input) -> Result<Package> {
    Ok(Package::new()
        .edit_table_cells(0usize, 0usize)?
        .set(A, input)?
        .commit()?
        .into_package())
}

// Compare the complete package (including cell encoding and rule caches)
// and separately check what reopens at the public API.
fn record(out: &mut Vec<u8>, label: &str, p: &Package) -> Result<Package> {
    let data = bytes(p)?;
    let reopened = Package::from_bytes(&data)?;
    assert_eq!(bytes(&reopened)?, data);
    writeln!(out, "{label} {}", data.len())?;
    out.extend_from_slice(&data);
    for cell in reopened.table(0usize, 0usize)?.unwrap().iter_cells() {
        writeln!(out, "{} {:?}", cell.position(), cell.value())?;
    }
    Ok(reopened)
}

fn native_cases(out: &mut Vec<u8>) -> Result {
    for value in [0.0, -0.0, 0.1, 0.2, 1.5, 12.75, 123.45, 1e-5, 1e18, 1e23] {
        let source = input_workbook(Input::number(value)?)?;
        let source = record(out, "float", &source)?;
        let Some(Value::Number(n)) = source.table(0usize, 0usize)?.unwrap().get(A) else {
            panic!("cell kind changed for {value}")
        };
        assert_eq!(n.get().to_bits(), value.to_bits());
        let formula = source
            .edit_table_cells(0usize, 0usize)?
            .set_formula(B, Expression::parse("=A1")?)?
            .commit()?
            .into_package();
        let formula = record(out, "reference", &formula)?;
        assert_eq!(cache(&formula, B)?, value.to_bits());
        for condition in [
            Condition::EqualTo(Number::new(value)?),
            Condition::GreaterThan(Number::new(1.0)?),
        ] {
            let rule = Rule::new(condition, Style::new(None, None, true)?);
            let changed = source
                .edit_table_cell_conditional_highlights(0usize, 0usize)?
                .set(A, [rule.clone()])?
                .commit()?
                .into_package();
            let changed = record(out, "highlight", &changed)?;
            assert_eq!(
                changed.table_cell_conditional_highlight(0usize, 0usize, A)?,
                Some(vec![rule])
            );
        }
    }
    let mut workbook = Package::new()
        .edit_table_lifecycle(0usize)?
        .add("Ranges", 256, 128)?
        .commit()?
        .into_package();
    for (formula, expected) in [("=SUM(A1:A2)", 1.5_f64), ("=SUM(A1:A2)+1", 2.5)] {
        workbook = workbook
            .edit_table_cells(0usize, 1usize)?
            .set(A, Input::number(1.5)?)?
            .set_formula(B, Expression::parse(formula)?)?
            .commit()?
            .into_package();
        let reopened = record(out, "replacement", &workbook)?;
        assert!(
            matches!(reopened.table(0usize,1usize)?.unwrap().formula_cache(B), Some(FormulaCachedValue::Number(value)) if value.get()==expected)
        );
    }
    Ok(())
}

fn reference_matches(file: &File, key: &str, op: CompareOp, literal: &str) -> Result<Vec<String>> {
    // Evaluate the generic comparator independently of the query walker.
    let test = Test::with_text(op, literal, (key == "value").then_some(ValueType::Scalar));
    let mut hits = Vec::new();
    for item in file.query("cell")? {
        let node = item?;
        let yes = if key == "text" {
            test.eval(node.view().text()?.as_deref().map(Scalar::Text))
        } else {
            let format = node.view().format()?;
            match format.into_iter().find(|prop| prop.key() == "value") {
                Some(prop) => test.eval(Some(prop.value().as_scalar())),
                None => test.eval(None),
            }
        };
        if yes {
            hits.push(node.path().to_string());
        }
    }
    Ok(hits)
}

fn selectors(out: &mut Vec<u8>) -> Result {
    let mut inputs = Vec::new();
    for text in [
        "10%",
        "15pt",
        "1e6145",
        "99999999999999999999999999999999999",
        "99999999999999999999999999999999999t",
        "1,234",
        "12cm",
        "3in",
        "2px",
        "2.0em",
        "123.0",
        "1",
        "0.1",
        "0.10000000000000001",
        "1.5cm",
        "20250101-TEST",
        "abc",
    ] {
        inputs.push((Input::text(text)?, text));
    }
    for seconds in [0.1, 0.5, 1.01, 86400.123, 123456.789, 182372.12345] {
        inputs.push((Input::date(seconds)?, "1"));
        inputs.push((Input::duration(seconds)?, "1"));
    }
    inputs.extend([
        (Input::boolean(true), "true"),
        (Input::boolean(false), "false"),
    ]);
    for (input, literal) in inputs {
        let package = Package::new()
            .edit_table_cells(0usize, 0usize)?
            .set(A, Input::number(1.0)?)?
            .set(B, input)?
            .commit()?
            .into_package();
        let file = litchi_ops::open_bytes(bytes(&package)?)?;
        for key in ["text", "value"] {
            for (symbol, op, text) in [
                ("=", CompareOp::Eq, literal),
                ("=", CompareOp::Eq, "1"),
                ("<", CompareOp::Lt, "2"),
                (">=", CompareOp::Ge, "1"),
            ] {
                let selector = format!("{TABLE}/cell[{key}{symbol}{text}]");
                let expected = reference_matches(&file, key, op, text)?;
                let hits = file
                    .query(selector.as_str())?
                    .map(|n| n.map(|n| n.path().to_string()))
                    .collect::<std::result::Result<Vec<_>, _>>()?;
                assert_eq!(hits, expected, "{literal} {selector}");
                writeln!(out, "{literal} {selector} {hits:?}")?;
                let result = file.set(selector.as_str(), props! {Key::wire("value")=>"changed"});
                if hits.is_empty() {
                    let error = result.unwrap_err();
                    assert_eq!(error.code(), litchi_ops::Code::ZeroMatches);
                    writeln!(out, "{:?}", error.code())?;
                } else {
                    let edited = litchi_ops::open_bytes(result?.to_bytes()?)?;
                    for pos in [A, B] {
                        let path = format!("{TABLE}/{pos}");
                        let new = edited
                            .get(path.as_str())?
                            .view()
                            .text()?
                            .unwrap()
                            .into_owned();
                        let old = file
                            .get(path.as_str())?
                            .view()
                            .text()?
                            .unwrap()
                            .into_owned();
                        assert_eq!(
                            new,
                            if hits.contains(&path) {
                                "changed"
                            } else {
                                &old
                            },
                            "{literal} {selector}"
                        );
                    }
                    writeln!(out, "{:?}", scalar_text(&edited)?)?;
                }
            }
        }
    }
    Ok(())
}

fn generated_workbooks() -> Result<Vec<u8>> {
    let mut data = Vec::new();
    native_cases(&mut data)?;
    #[cfg(test)]
    let native_len = data.len();
    selectors(&mut data)?;
    #[cfg(test)]
    {
        // The original executable emitted the package bytes, cell kinds,
        // cache values, query hits and mutation decisions in this order.
        let (native, selectors) = data.split_at(native_len);
        assert_eq!(
            soapberry_zip::crc32(native),
            0xb16e_de94,
            "native encodings"
        );
        assert_eq!(
            soapberry_zip::crc32(selectors),
            0x7fba_5b94,
            "selector results"
        );
    }
    Ok(data)
}

#[cfg(not(test))]
fn main() -> Result {
    if let Some(root) = std::env::args_os().nth(1) {
        let root = std::path::Path::new(&root);
        return Ok(std::fs::write(
            root.join("observations"),
            legacy::observations(Some(root))?,
        )?);
    }
    std::io::stdout().write_all(&generated_workbooks()?)?;
    Ok(())
}

#[test]
fn generated_workbooks_match_the_original_decisions_and_encodings() -> Result {
    let observed = generated_workbooks()?;
    if let Some(path) = std::env::var_os("LITCHI_NUMBERS_REFERENCE") {
        let original = std::fs::read(path)?;
        assert_eq!(original.len(), observed.len());
        assert_eq!(
            original.iter().zip(&observed).position(|(a, b)| a != b),
            None,
            "first differing byte"
        );
    }
    Ok(())
}

#[test]
fn float_ties_keep_their_kind_and_cache_bits() -> Result {
    let expression = Expression::parse("=A1")?;
    for i in 0..240 {
        let step = 2.0 * f64::from(i);
        let value = match i % 4 {
            0 => 123_456_789_012_345.0 + step + 0.125,
            1 => 1_000_000_000_000_000.0 + step + 0.25,
            2 => -123_456_789_012_345.0 - step - 0.125,
            _ => -1_000_000_000_000_000.0 - step - 0.25,
        };
        let before = input_workbook(Input::number(value)?)?;
        let reopened = Package::from_bytes(&bytes(&before)?)?;
        for package in [
            Package::new()
                .edit_table_cells(0usize, 0usize)?
                .set(A, Input::number(value)?)?
                .set_formula(B, expression.clone())?
                .commit()?
                .into_package(),
            reopened
                .edit_table_cells(0usize, 0usize)?
                .set_formula(B, expression.clone())?
                .commit()?
                .into_package(),
            Package::new()
                .edit_table_cells(0usize, 0usize)?
                .set_formula(B, Expression::parse(&format!("={value}"))?)?
                .commit()?
                .into_package(),
        ] {
            let candidate = Package::from_bytes(&bytes(&package)?)?;
            assert_eq!(cache(&candidate, B)?, value.to_bits(), "{value}");
        }
    }
    Ok(())
}

#[path = "numbers_compatibility/legacy.rs"]
mod legacy;

#[test]
fn original_float_workbooks_keep_their_values_selectors_formulas_and_highlights() -> Result {
    let root = std::env::var_os("LITCHI_NUMBERS_LEGACY").map(std::path::PathBuf::from);
    let data = legacy::observations(root.as_deref())?;
    if let Some(root) = root {
        let original = std::fs::read(root.join("observations"))?;
        assert_eq!(original.len(), data.len());
        assert_eq!(original.iter().zip(&data).position(|(a, b)| a != b), None);
    }
    assert_eq!(soapberry_zip::crc32(&data), 0xf135_fc4d);
    Ok(())
}

#[test]
fn native_and_unified_zero_replacements_preserve_sign_and_cache() -> Result {
    for (old, new) in [(0., -0.), (-0., 0.)] {
        for dependent in [true, false] {
            let blank = Package::new();
            let mut edit = blank
                .edit_table_cells(0usize, 0usize)?
                .set(A, Input::number(old)?)?;
            if dependent {
                edit = edit.set_formula(B, Expression::parse("=A1")?)?;
            }
            let before = bytes(edit.commit()?.package())?;
            let package = Package::from_bytes(&before)?;
            let replacement = package
                .edit_table_cells(0usize, 0usize)?
                .set(A, Input::number(new)?)?
                .commit()?;
            assert!(!replacement.diagnostics().changed());
            assert!(bytes(replacement.package())? == before);
            let file = litchi_ops::open_bytes(before.clone())?;
            for edit in [
                file.set("/sheet[1]/table[1]/A1", props! {Key::wire("value")=>0_i64}),
                file.set("/sheet[1]/table[1]/A1", props! {Key::wire("value")=>0_u64}),
                file.set("/sheet[1]/table[1]/A1", props! {Key::wire("value")=>new}),
            ] {
                let output = edit?.to_bytes()?;
                assert!(before == output);
                if dependent {
                    assert_eq!(cache(&Package::from_bytes(&output)?, B)?, old.to_bits());
                }
            }
        }
    }
    Ok(())
}

#[test]
fn csv_numbers_use_the_native_setter_for_each_accepted_spelling() -> Result {
    use litchi_ops::import::Options;
    let blank = litchi_ops::open_bytes(bytes(&Package::new())?)?;
    for field in [
        "0",
        "-0.000e+42",
        "00000.000",
        "+.50",
        "-02.5000",
        "1.",
        "10.0",
        "0.1",
        "0.3",
        "19.99",
        "2.675",
        "0.3333333333333333",
        "1e-300",
        "1.7976931348623157e308",
        "5e-324",
        "9007199254740992",
        "1000000000000000100",
        "1.2345678901234513e14",
        "1e+23",
    ] {
        let number = field.parse::<f64>()?;
        let native = input_workbook(Input::number(number)?);
        let csv = blank.import(TABLE, field.as_bytes(), &Options::csv());
        match native {
            Ok(package) => {
                let commit = csv?;
                assert_eq!(commit.value().numbers(), 1, "{field}");
                assert!(commit.file().to_bytes()? == bytes(&package)?, "{field}");
            },
            Err(_) => {
                let direct = blank
                    .set("/sheet[1]/table[1]/A1", props! {Key::wire("value")=>number})
                    .unwrap_err();
                assert_eq!(csv.unwrap_err().code(), direct.code(), "{field}");
            },
        }
    }
    Ok(())
}

#[test]
fn native_formula_literals_keep_their_original_binary64_parser() -> Result {
    let package = input_workbook(Input::number(1.)?)?;
    for text in [
        "1152921504606846976",
        "123456789012345.125",
        "1000000000000000.25",
    ] {
        let expr = format!("={text}");
        let edited = package
            .edit_table_cells(0usize, 0usize)?
            .set_formula(B, Expression::parse(&expr)?)?
            .commit()?;
        let file = litchi_ops::open_bytes(bytes(&package)?)?;
        let via_ops = file.set(
            "/sheet[1]/table[1]/B1",
            props! {Key::wire("formula")=>expr.as_str()},
        )?;
        let raw = via_ops.to_bytes()?;
        assert!(raw == bytes(edited.package())?);
        assert_eq!(
            cache(&Package::from_bytes(&raw)?, B)?,
            text.parse::<f64>()?.to_bits()
        );
    }
    Ok(())
}

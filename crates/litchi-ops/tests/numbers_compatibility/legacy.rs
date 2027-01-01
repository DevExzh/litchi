//! Supply a directory argument to the standalone generator to save the
//! original packages. LITCHI_NUMBERS_LEGACY points the test at that directory.
//! The checksum also covers ordinary runs with no external data.
use super::*;
use litchi_core::sheet::{Cell as _, CellValue, WorkbookTrait, Worksheet as _};
use litchi_numbers::cell::conditional_highlight::Range;
use soapberry_zip::crc32;
use std::{fs, path::Path};

// Preserve the original byte comparison, including every selector and
// mutation decision. Only the plain-text projection now renders typed
// dates, durations and saved formula results. Check both representations.
pub(super) fn observed_text(file: &File) -> litchi_ops::Result<String> {
    let File::Numbers(numbers) = file else {
        panic!("expected a Numbers workbook")
    };
    let project = |render: fn(&litchi_numbers::table::Cell) -> String| {
        let mut lines = Vec::new();
        for sheet in numbers.numbers().unwrap().sheets() {
            lines.push(sheet.name().to_owned());
            for table in sheet.tables() {
                lines.push(table.name().to_owned());
                lines.extend(table.iter_cells().map(render));
            }
        }
        lines.retain(|line| !line.is_empty());
        lines.join("\n")
    };
    // Numbers plain text keeps lowercase booleans and intervening zero
    // duration units. The standalone generator also targets the older API.
    #[cfg(test)]
    assert_eq!(
        file.text()?,
        project(|cell| cell.display_value().to_string())
    );
    Ok(project(|cell| cell.value().as_text()))
}

fn reopen(directory: Option<&Path>, name: &str, source: &Package) -> Result<Package> {
    let data = bytes(source)?;
    if let Some(root) = directory {
        let path = root.join(name);
        #[cfg(not(test))]
        fs::write(&path, &data)?;
        let original = fs::read(&path)?;
        assert!(data == original, "native encoding changed in {name}");
        return Ok(Package::from_bytes(&original)?);
    }
    Ok(Package::from_bytes(&data)?)
}

fn highlight(out: &mut Vec<u8>, source: &Package, index: usize, condition: Condition) -> Result {
    let rule = Rule::new(condition, Style::new(None, None, true)?);
    let edited = source
        .edit_table_cell_conditional_highlights(0usize, index)?
        .set(A, [rule.clone()])?
        .commit()?;
    let data = bytes(edited.package())?;
    let reopened = Package::from_bytes(&data)?;
    assert_eq!(
        reopened.table_cell_conditional_highlight(0usize, index, A)?,
        Some(vec![rule])
    );
    writeln!(out, "highlight {}", crc32(&data))?;
    Ok(())
}

fn legacy_caches(out: &mut Vec<u8>, directory: Option<&Path>) -> Result {
    for (i, expr) in [
        "=1000000000000000+1/4",
        "=123456789012345+1/8",
        "=1+2",
        "=1000000000000000.3",
    ]
    .iter()
    .enumerate()
    {
        let edited = Package::new()
            .edit_table_cells(0usize, 0usize)?
            .set_formula(A, Expression::parse(expr)?)?
            .commit()?;
        let source = reopen(
            directory,
            &format!("legacycf-base-{i}.numbers"),
            edited.package(),
        )?;
        writeln!(
            out,
            "{expr} {} {}",
            crc32(&bytes(&source)?),
            cache(&source, A)?
        )?;
        for condition in [
            Condition::NumberIsPositive,
            Condition::CellIsNotBlank,
            Condition::GreaterThan(Number::new(3.)?),
        ] {
            highlight(out, &source, 0, condition)?;
        }
    }
    Ok(())
}

fn tied_cell(
    out: &mut Vec<u8>,
    directory: Option<&Path>,
    i: usize,
    source: &Package,
    index: usize,
) -> Result {
    let mut state = (i as u64 + 7) * 7_212_353_819 + 137;
    let mut pick = |limit: usize| {
        state ^= state << 13;
        state ^= state >> 7;
        state ^= state << 17;
        state as usize % limit
    };
    let offset = pick(400_000) as f64 - 200_000.;
    let value = if i.is_multiple_of(12) {
        123_456_789_012_345.0 + 0.125 + offset
    } else {
        -1_000_000_000_000_000.0 - 0.25 + offset
    };
    let text = [
        "10%",
        "15pt",
        "3in",
        "0.1",
        "15",
        "1e6145",
        "-1e-400",
        "2,301",
        "99999999999999999999999999999999999t",
        "9007199254740993",
        "1.25em",
        "OAK",
        "1.125",
        "1.5cm",
        "TRUE",
        "0.10000000000000001",
    ][pick(16)];
    let second = match pick(6) {
        0 => Input::date(i as f64 * 86400. + 0.1)?,
        1 => Input::duration(i as f64 + 0.25)?,
        2 => Input::boolean(i % 2 == 1),
        3 => Input::number(value)?,
        _ => Input::text(text)?,
    };
    let row = if index == 0 {
        1 + pick(4)
    } else {
        126 + pick(132)
    } as u32;
    let literal = match pick(6) {
        0 => value.to_string(),
        1 => format!("{value:e}"),
        2 => text.to_owned(),
        3 => "1".to_owned(),
        4 => "0".to_owned(),
        _ => (value + 1.).to_string(),
    };
    let op = ["=", "!=", ">=", "<", ">", "<="][pick(6)];
    let expr = match pick(8) {
        0 => "=A1".to_owned(),
        1 => "=A1*2".to_owned(),
        2 => format!("=SUM(A1:A{})", row + 1),
        3 => format!("=SUM(A1:A{})+1", row + 1),
        4 => format!("=A1-{value}"),
        5 => format!("={value}"),
        6 => format!("=A1+SUM(A1:A{})", row + 1),
        _ => "=A1>0".to_owned(),
    };
    let n = Number::new(value)?;
    let range = Range::new(Number::new(value - 2.)?, n)?;
    let condition = match pick(10) {
        0 => Condition::EqualTo(n),
        1 => Condition::NotEqualTo(n),
        2 => Condition::GreaterThan(n),
        3 => Condition::LessThan(n),
        4 => Condition::Between(range),
        5 => Condition::LessThanOrEqualTo(n),
        6 => Condition::NumberIsNegative,
        7 => Condition::GreaterThanOrEqualTo(n),
        8 => Condition::NotBetween(range),
        _ => Condition::NumberIsPositive,
    };
    let edited = source
        .edit_table_cells(0usize, index)?
        .set(A, Input::number(value)?)?
        .set(B, second)?
        .set(At::new(row, 0), Input::number(2.)?)?
        .commit()?;
    let original = reopen(
        directory,
        &format!("from-base/{i}.numbers"),
        edited.package(),
    )?;
    let table = original.table(0usize, index)?.unwrap();
    assert!(matches!(table.get(A), Some(Value::Number(v)) if v.get()==value));
    let data = bytes(&original)?;
    let file = litchi_ops::open_bytes(data.clone())?;
    let book = file.workbook()?;
    let sheet = WorkbookTrait::worksheet_by_index(&book, index)?;
    assert_eq!(sheet.cell(1, 1)?.value(), &CellValue::Float(value));
    writeln!(
        out,
        "{i} {} {:?} {:?} {:?} {}",
        crc32(&data),
        table.get(A),
        table.get(B),
        observed_text(&file)?,
        crc32(table.to_csv().as_bytes())
    )?;
    for key in ["value", "text"] {
        let selector = format!("/sheet[1]/table[{}]/cell[{key}{op}{literal}]", index + 1);
        let hits = file
            .query(selector.as_str())?
            .map(|node| node.map(|n| n.path().to_string()))
            .collect::<std::result::Result<Vec<_>, _>>()?;
        let mutation = file
            .set(selector.as_str(), props! {Key::wire("value")=>"chosen"})
            .and_then(|p| observed_text(&litchi_ops::open_bytes(p.to_bytes()?)?))
            .map_err(|e| e.code());
        writeln!(out, "{selector} {hits:?} {mutation:?}")?;
    }
    let at = At::new(row, 2);
    let formula = original
        .edit_table_cells(0usize, index)?
        .set_formula(at, Expression::parse(&expr)?)?
        .commit()?;
    let data = bytes(formula.package())?;
    let changed = Package::from_bytes(&data)?;
    let cache = changed.table(0usize, index)?.unwrap().formula_cache(at);
    writeln!(out, "{expr} {} {cache:?}", crc32(&data))?;
    highlight(out, &original, index, condition)
}

fn mixed_cells(out: &mut Vec<u8>) -> Result {
    for literal in [
        "99999999999999999999999999999999999t",
        "1e6145",
        "1e-6200",
        "99999999999999999999999999999999999",
        "10%",
        "1e+12345678901234",
        "1,234",
        "123456789012345.12",
        "0.10000000000000001",
    ] {
        let sample = Package::new()
            .edit_table_cells(0usize, 0usize)?
            .set(A, Input::number(1.)?)?
            .set(B, Input::text(literal)?)?
            .commit()?;
        let file = litchi_ops::open_bytes(bytes(sample.package())?)?;
        for op in ["=", "!=", ">=", "<"] {
            let selector = format!("{TABLE}/cell[text{op}{literal}]");
            let hits = file
                .query(selector.as_str())?
                .map(|node| node.map(|n| n.path().to_string()))
                .collect::<std::result::Result<Vec<_>, _>>()?;
            let mutation = file
                .set(selector.as_str(), props! {Key::wire("value")=>"changed"})
                .and_then(|p| observed_text(&p))
                .map_err(|e| e.code());
            writeln!(out, "{selector} {hits:?} {mutation:?}")?;
        }
    }
    Ok(())
}

pub(super) fn observations(directory: Option<&Path>) -> Result<Vec<u8>> {
    #[cfg(not(test))]
    if let Some(root) = directory {
        fs::create_dir_all(root.join("from-base"))?;
    }
    let mut out = Vec::new();
    legacy_caches(&mut out, directory)?;
    mixed_cells(&mut out)?;
    mixed_formula_values(&mut out, directory)?;
    numeric_selectors(&mut out, directory)?;
    let blank = Package::new();
    // Keep the original sparse source for the byte-level comparisons.
    // Newly added tables include an empty second tile.
    let large = Package::from_bytes(include_bytes!(
        "../../../../test-data/iwork/synthetic/numbers/sparse-table.numbers"
    ))?;
    for pair in 0..150 {
        let index = pair % 2;
        let source = if index == 0 { &blank } else { &large };
        for i in [12 * pair, 12 * pair + 1] {
            tied_cell(&mut out, directory, i, source, index)?;
        }
    }
    Ok(out)
}

// Read the original packages with both a decimal scalar and a formula.
// The scalar must survive both native and unified reads exactly.
fn mixed_formula_values(out: &mut Vec<u8>, directory: Option<&Path>) -> Result {
    for (i, number) in [
        0.3,
        0.35,
        0.7,
        2.675,
        19.99,
        1_000_000_000_000_000.0 + 0.75,
        1e-314,
        f64::from_bits(1),
        1e-300,
        0.125,
        1.23,
        123_456_789_012_345.0 + 0.125,
    ]
    .into_iter()
    .enumerate()
    {
        let edit = Package::new()
            .edit_table_cells(0usize, 0usize)?
            .set(A, Input::number(number)?)?
            .set_formula(B, Expression::parse("=1+1")?)?
            .commit()?;
        let p = reopen(directory, &format!("mixed-{i}.numbers"), edit.package())?;
        let table = p.table(0usize, 0usize)?.unwrap();
        let file = litchi_ops::open_bytes(bytes(&p)?)?;
        let book = file.workbook()?;
        let sheet = WorkbookTrait::worksheet_by_index(&book, 0)?;
        #[cfg(test)]
        {
            assert!(
                matches!(table.get(A), Some(Value::Number(v)) if v.get().to_bits() == number.to_bits()),
                "{number}"
            );
            assert_eq!(sheet.cell(1, 1)?.value(), &CellValue::Float(number));
            let hits = file
                .query(format!("{TABLE}/cell[value={number}]").as_str())?
                .collect::<litchi_ops::Result<Vec<_>>>()?;
            assert_eq!(hits.len(), 1, "{number}");
            assert_eq!(hits[0].path().to_string(), format!("{TABLE}/A1"));
        }
        writeln!(
            out,
            "{number} {:?} {:?} {:?} {:?} {:?}",
            table.get(A),
            table.to_csv(),
            observed_text(&file)?,
            sheet.cell(1, 1)?.value(),
            table.formula_cache(B)
        )?;
        selector_results(out, &file, &number.to_string())?;
        highlight(out, &p, 0, Condition::EqualTo(Number::new(number)?))?;
    }
    Ok(())
}

fn selector_results(out: &mut Vec<u8>, file: &File, literal: &str) -> Result {
    for key in ["value", "text"] {
        for op in ["=", "!=", ">", "<", ">=", "<="] {
            let selector = format!("{TABLE}/cell[{key}{op}{literal}]");
            let hits = file
                .query(selector.as_str())?
                .map(|n| n.map(|n| n.path().to_string()))
                .collect::<std::result::Result<Vec<_>, _>>()?;
            write!(out, "{selector} {hits:?}")?;
            if matches!(op, "=" | "!=" | "<") {
                let outcome = file
                    .set(selector.as_str(), props! {Key::wire("value")=>"HIT"})
                    .and_then(|change| observed_text(&litchi_ops::open_bytes(change.to_bytes()?)?))
                    .map_err(|e| e.code());
                write!(out, " {outcome:?}")?;
            }
            writeln!(out)?;
        }
    }
    Ok(())
}

fn numeric_selectors(out: &mut Vec<u8>, directory: Option<&Path>) -> Result {
    let examples = [
        (0.1, "0.10000000000000001", "0.1+"),
        (1.23, "1.230000000000000001", "1.23-"),
        (0., "1e-400", "1pc"),
        (-0., "-1e-400", "1mm"),
        (1., "1.00000000000000001", "1e400"),
        (
            9_007_199_254_740_992.,
            "9007199254740993",
            "9,007,199,254,740,993",
        ),
        (
            -9_007_199_254_740_992.,
            "-9007199254740993",
            "'(9,007,199,254,740,993)'",
        ),
        (1e23, "99999999999999999999999", "1e6145"),
        (
            123_456_789_012_345.0 + 0.125,
            "123456789012345.121",
            "123456789012345.12",
        ),
        (
            -1_000_000_000_000_000.0 - 0.25,
            "-1000000000000000.2501",
            "1q",
        ),
        (8.125, "8.12500000000000001", "8.125%"),
        (-0.1, "-0.10000000000000001", "¤0.1"),
    ];
    for (i, (x, target, other)) in examples.into_iter().enumerate() {
        for mixed in [false, true] {
            let blank = Package::new();
            let mut edit = blank
                .edit_table_cells(0usize, 0usize)?
                .set(A, Input::number(x)?)?
                .set(B, Input::text(target)?)?
                .set(At::new(0, 2), Input::boolean(i % 2 == 1))?
                .set(At::new(0, 3), Input::date((i + 1) as f64 * 86400.)?)?
                .set(At::new(0, 4), Input::duration((i + 1) as f64 * 60.)?)?
                .set(At::new(1, 0), Input::number((i + 1) as f64 / 8.)?)?;
            if mixed {
                let expr = [
                    "=1000000000000000+1/4",
                    "=123456789012345+1/8",
                    "=A1",
                    "=A1*2",
                    "=1+2",
                    "=A1>0",
                ][i % 6];
                edit = edit.set_formula(At::new(1, 1), Expression::parse(expr)?)?;
            }
            let p = reopen(
                directory,
                &format!("selectors-{mixed}-{i}.numbers"),
                edit.commit()?.package(),
            )?;
            let f = litchi_ops::open_bytes(bytes(&p)?)?;
            selector_results(out, &f, target)?;
            selector_results(out, &f, other)?;
            selector_results(out, &f, &format!("{x:e}"))?;
            selector_results(out, &f, &format!("{target}pt"))?;
        }
    }
    let p = Package::new()
        .edit_table_cells(0usize, 0usize)?
        .set(A, Input::number(9_007_199_254_740_992.)?)?
        .set(B, Input::number(1.)?)?
        .commit()?;
    let file = litchi_ops::open_bytes(bytes(p.package())?)?;
    for literal in [
        "9007199254740993emu",
        "9007199254740992emu",
        "9007199254740994emu",
        "9007199254740993EMU",
        "1mm",
        "1pc",
        "1q",
        "1Q",
        "1pt",
        "1%",
        "2px",
        "1.25em",
        "1.5cm",
        "3in",
        "1,234",
        "1e-6200",
        "-1e400",
    ] {
        selector_results(out, &file, literal)?;
    }
    Ok(())
}

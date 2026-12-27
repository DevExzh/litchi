//! Formulas as long as Excel allows convert on a thread with a small stack.

#![cfg(feature = "sheet")]

use litchi_convert::{Category, FileFormat, Options, Reason, convert};

/// A workbook with `formula` in a cell, a name, a conditional format and a
/// validation.
fn workbook(formula: &str) -> Vec<u8> {
    let bytes = include_bytes!("../../../test-data/ooxml/xlsx/InlineString.xlsx");
    let mut package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let mut replace = |part: &str, edits: &[(&str, String)]| {
        let uri = litchi_opc::PackURI::new(part).unwrap();
        let blob = package.get_part(&uri).unwrap().blob();
        let mut xml = std::str::from_utf8(blob).unwrap().to_owned();
        for (tag, added) in edits {
            assert!(xml.contains(tag), "{tag}");
            xml = xml.replace(tag, added);
        }
        package
            .replace_part_payloads(vec![(uri, xml.into_bytes())])
            .unwrap();
    };
    let formula = formula.replace('&', "&amp;");
    let absolute = formula.replace("A1", "Sheet1!$A$1");
    replace(
        "/xl/worksheets/sheet1.xml",
        &[
            (
                "</x:row>",
                format!(r#"<x:c r="E1"><x:f>{formula}</x:f><x:v>7</x:v></x:c></x:row>"#),
            ),
            (
                "</x:sheetData>",
                format!(
                    r#"</x:sheetData><x:conditionalFormatting sqref="H1:H4"><x:cfRule type="expression" priority="1"><x:formula>{formula}</x:formula></x:cfRule></x:conditionalFormatting><x:dataValidations count="1"><x:dataValidation type="custom" sqref="I1:I4"><x:formula1>{formula}</x:formula1></x:dataValidation></x:dataValidations>"#
                ),
            ),
        ],
    );
    replace(
        "/xl/workbook.xml",
        &[(
            "</sheets>",
            format!(
                r#"</sheets><definedNames><definedName name="chain">{absolute}</definedName></definedNames>"#
            ),
        )],
    );
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    output
}

/// Convert, read what was written, and return whether every formula was kept.
fn keeps_formulas(input: &[u8], format: FileFormat) -> bool {
    lost(input, format).is_empty()
}

/// Convert, read what was written, and return where formulas were lost.
fn lost(input: &[u8], format: FileFormat) -> Vec<Category> {
    // Unoptimized, 256 groups alone need more than 512 KiB in the parser.
    let stack = if cfg!(debug_assertions) {
        2 << 20
    } else {
        512 << 10
    };
    std::thread::scope(|scope| {
        std::thread::Builder::new()
            .stack_size(stack)
            .spawn_scoped(scope, || {
                let converted = convert(input, format, &Options::new()).unwrap();
                // ODS is not read here. Its writer lists what it leaves out.
                if format != FileFormat::Ods {
                    convert(&converted.output, FileFormat::Xlsx, &Options::new()).unwrap();
                }
                let findings = converted.report.findings().iter();
                findings
                    .filter(|finding| {
                        matches!(
                            finding.reason,
                            Reason::CachedValueOnly
                                | Reason::FormulaNotTranslatable
                                | Reason::NotRepresentable
                        )
                    })
                    .map(|finding| finding.category)
                    .collect()
            })
            .unwrap()
            .join()
            .unwrap()
    })
}

#[test]
fn long_chains_convert_on_a_small_stack() {
    // The count XLS keeps in its 1,800 bytes of tokens and XLSB in its 16,384
    // bytes, and the count that fills Excel's 8,192 characters.
    for (repeated, xls, xlsb, longest) in [
        ("+1", 400, 4000, 4095),
        ("&1", 400, 4000, 4095),
        ("^1", 400, 4000, 4095),
        ("=1", 400, 4000, 4095),
        ("%", 1000, 8190, 8190),
        (",A1", 80, 1500, 2730),
        (" A1", 80, 1500, 2730),
    ] {
        let input = |count| workbook(&format!("A1{}", repeated.repeat(count)));
        for (count, target) in [(xls, FileFormat::Xls), (xlsb, FileFormat::Xlsb)] {
            let missing = lost(&input(count), target);
            if repeated.ends_with("A1") {
                // Only the two rules lose a root union or intersection.
                assert_eq!(missing.len(), 2, "{target:?} {repeated:?}: {missing:?}");
                assert!(missing.contains(&Category::ConditionalFormatting));
                assert!(missing.contains(&Category::DataValidation));
            } else {
                assert!(missing.is_empty(), "{target:?} {repeated:?}: {missing:?}");
            }
        }
        let input = input(longest);
        assert!(keeps_formulas(&input, FileFormat::Ods), "{repeated:?}");
        assert!(!keeps_formulas(&input, FileFormat::Xls), "{repeated:?}");
        keeps_formulas(&input, FileFormat::Xlsb);
    }
}

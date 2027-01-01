//! Array-result invalidation on worksheets other than the edited sheet.

use super::support::two_sheet_workbook;
use crate::{Cell, Package, WorksheetKind};

mod strings;

fn with_cell(body: &str) -> Package {
    let source = two_sheet_workbook(WorksheetKind::Worksheet);
    let mut opc = source.inner.package.clone();
    let sheet = opc.get_part_mut(&source.inner.sheets[1].part_uri).unwrap();
    sheet.set_blob(format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" {body}</c></row></sheetData></worksheet>"#
    ).into_bytes());
    Package::from_opc(opc).unwrap()
}

fn change_input(source: &Package, value: i32) -> Package {
    let mut edit = source.edit().unwrap();
    edit.sheet(0usize)
        .unwrap()
        .unwrap()
        .set("A3", value)
        .unwrap();
    edit.commit().unwrap().into_package()
}

#[test]
fn ordinary_text_does_not_materialize_an_unedited_sheet() {
    for text in ["plain", "array", "&#65;", "&lt;f t=&quot;array&quot;&gt;"] {
        let source = with_cell(&format!(r#"t="inlineStr"><is><t>{text}</t></is>"#));
        let sheet = source.sheet(1usize).unwrap().unwrap();
        assert!(sheet.data.cells.get().is_none());
        let after = change_input(&source, 97);
        assert_eq!(
            after.inner.sheets[1].has_formulas.get(),
            Some(&false),
            "{text}"
        );
        assert!(sheet.data.cells.get().is_none(), "{text}");
        let _ = change_input(&after, 98);
        assert!(after.inner.sheets[1].cells.get().is_none(), "{text}");
    }
}

#[test]
fn only_a_cell_array_attribute_requires_the_store() {
    for body in [
        r#"t="inlineStr"><is><t><![CDATA[<f t="array">]]></t></is>"#,
        r#"><!--<f t="array">--><v>5</v>"#,
        r#"t="str"><f>"array"</f><v>array</v>"#,
        r#"t="str"><f t="normal">"array"</f><v>array</v>"#,
    ] {
        let source = with_cell(body);
        let _ = change_input(&source, 97);
        assert!(source.inner.sheets[1].cells.get().is_none(), "{body}");
    }
}

#[test]
fn prefixed_and_escaped_array_types_still_invalidate() {
    let source = with_cell(
        r#"><s:f xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        ref="A1" t='arr&#97;y'>Sheet1!A3</s:f><v>5</v>"#,
    );
    let after = change_input(&source, 97);
    let sheet = after.sheet(1usize).unwrap().unwrap();
    let Some(Cell::Formula(f)) = sheet.cell("A1").unwrap().stored() else {
        panic!("lost array formula");
    };
    assert!(f.cached().is_none());
}

#[test]
fn presence_follows_unchanged_xml_and_expires_on_replacement() {
    let source = with_cell("><v>1</v>");
    let mut formatting = source.edit().unwrap();
    formatting
        .sheet(0usize)
        .unwrap()
        .unwrap()
        .number_format("A3", Some("0.00"))
        .unwrap();
    let styled = formatting.commit().unwrap().into_package();
    assert_eq!(styled.inner.sheets[1].has_formulas.get(), None);
    let after = change_input(&styled, 97);
    assert_eq!(after.inner.sheets[1].has_formulas.get(), Some(&false));

    let mut edit = after.edit().unwrap();
    edit.sheet(1usize)
        .unwrap()
        .unwrap()
        .edit_array(
            crate::Rect::from_a1("B1").unwrap(),
            Some("Sheet1!A3"),
            &[97.into()],
            false,
        )
        .unwrap();
    let updated = edit.commit().unwrap().into_package();
    assert_eq!(updated.inner.sheets[1].has_formulas.get(), None);
    let changed = change_input(&updated, 98);
    let sheet = changed.sheet(1usize).unwrap().unwrap();
    let Some(Cell::Formula(f)) = sheet.cell("B1").unwrap().stored() else {
        panic!("lost new array formula");
    };
    assert!(f.cached().is_none());
}

#[test]
fn two_input_table_tracks_corner_and_trial_values_across_catalog_changes() {
    use crate::workbook::settings::Update;
    let input = include_bytes!(
        "../../../../../../test-data/microsoft-office/excel/excel-formula-owners.xlsx"
    );
    let present = |package: &Package| {
        let tab = package.sheet(0usize).unwrap().unwrap();
        matches!(tab.cell("M4").unwrap().stored(), Some(Cell::Formula(f)) if f.cached().is_some())
    };
    for loaded in [false, true] {
        let source = Package::from_bytes(input).unwrap();
        if loaded {
            assert!(present(&source));
        }
        let mut rename = source.edit().unwrap();
        rename
            .tab(1usize)
            .unwrap()
            .unwrap()
            .rename("Other")
            .unwrap();
        let renamed = rename.commit().unwrap();
        assert!(present(renamed.package()));
        assert!(
            renamed
                .package()
                .apply(&renamed.patch().inverse())
                .unwrap()
                .package()
                .same_content(&source)
                .unwrap()
        );
        let mut add = source.edit().unwrap();
        add.add("Extra").unwrap();
        assert!(present(add.commit().unwrap().package()));
        let update = Update {
            date_1904: Some(true),
            ..Update::default()
        };
        assert!(present(
            source
                .set_workbook_settings(update, Default::default())
                .unwrap()
                .package()
        ));
        for input in ["H4", "M3", "L5"] {
            let mut edit = source.edit().unwrap();
            edit.sheet(0usize)
                .unwrap()
                .unwrap()
                .set(input, 100)
                .unwrap();
            assert!(!present(edit.commit().unwrap().package()), "{input}");
        }
    }
}

#[test]
fn encoded_parts_clear_only_readers_and_restore_original_bytes() {
    for (encoding, bom) in [
        ("UTF-16LE", true),
        ("UTF-16BE", true),
        ("UTF-16LE", false),
        ("UTF-16BE", false),
        ("US-ASCII", false),
        ("ISO-8859-1", false),
        ("windows-1252", false),
        ("unknown-encoding", false),
    ] {
        let source = with_cell(
            r#"><f>Sheet1!A3</f><v>5</v></c><c r="B1"><f>A1+1</f><v>6</v></c><c r="C1"><f>3+4</f><v>7</v>"#,
        );
        let mut opc = source.inner.package.clone();
        let uri = &source.inner.sheets[1].part_uri;
        let part = opc.get_part_mut(uri).unwrap();
        let text = format!(
            r#"<?xml version="1.0" encoding="{encoding}"?>{}"#,
            std::str::from_utf8(part.blob()).unwrap()
        );
        let bytes = if encoding.starts_with("UTF-16") {
            let encode = if encoding.ends_with("LE") {
                u16::to_le_bytes
            } else {
                u16::to_be_bytes
            };
            bom.then_some(0xfeff)
                .into_iter()
                .chain(text.encode_utf16())
                .flat_map(encode)
                .collect()
        } else {
            text.into_bytes()
        };
        part.set_blob(bytes.clone());
        let original = Package::from_opc(opc).unwrap();
        let mut edit = original.edit().unwrap();
        edit.sheet(0usize).unwrap().unwrap().set("A3", 6).unwrap();
        let changed = edit.commit().unwrap();
        let after = changed.package();
        if encoding != "unknown-encoding" {
            let sheet = after.sheet(1usize).unwrap().unwrap();
            for (at, cached) in [("A1", false), ("B1", false), ("C1", true)] {
                assert!(
                    matches!(sheet.cell(at).unwrap().stored(), Some(Cell::Formula(f)) if f.cached().is_some() == cached),
                    "{encoding} {at}"
                );
            }
        } else {
            assert_eq!(after.opc().get_part(uri).unwrap().blob(), bytes);
            assert!(after.tolerance_report().iter().any(|d| d.sheet == Some(1)
                && matches!(
                    d.defect,
                    crate::Defect::Worksheet(crate::WorksheetDefect::UnsupportedEncoding)
                )));
        }
        let undone = after.apply(&changed.patch().inverse()).unwrap();
        assert_eq!(undone.package().opc().get_part(uri).unwrap().blob(), bytes);
    }
}

#[test]
fn bulk_clears_preserve_patch_order_and_both_endpoints() {
    use std::fmt::Write as _;
    let base = Package::new().unwrap();
    let mut opc = base.inner.package.clone();
    let mut xml = String::from(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
    );
    for n in 1..=4200 {
        write!(
            xml,
            r#"<row r="{n}"><c r="B{n}"><f>A1*2</f><v>4</v></c></row>"#
        )
        .unwrap();
    }
    xml.push_str("</sheetData></worksheet>");
    opc.get_part_mut(&base.inner.sheets[0].part_uri)
        .unwrap()
        .set_blob(xml.into_bytes());
    let source = Package::from_opc(opc).unwrap();
    let mut edit = source.edit().unwrap();
    let mut sheet = edit.sheet(0usize).unwrap().unwrap();
    for at in ["A1", "C3", "A421", "C4200"] {
        sheet.set(at, 7).unwrap();
    }
    let changed = edit.commit().unwrap();
    let cells = changed
        .patch()
        .changes()
        .iter()
        .filter_map(|c| c.cell().map(|(at, _, _)| at))
        .collect::<Vec<_>>();
    assert_eq!(cells.len(), 4204);
    assert!(cells.windows(2).all(|pair| pair[0] < pair[1]));
    let restored = changed.package().apply(&changed.patch().inverse()).unwrap();
    assert!(source.same_content(restored.package()).unwrap());
    let again = restored.package().apply(changed.patch()).unwrap();
    assert!(again.package().same_content(changed.package()).unwrap());
}

#[test]
fn encoding_finding_is_specific_to_formula_sheets() {
    for (body, warning) in [("><v>5</v>", false), ("><f>Sheet1!A3</f><v>5</v>", true)] {
        let source = with_cell(body);
        let mut opc = source.inner.package.clone();
        let part = opc.get_part_mut(&source.inner.sheets[1].part_uri).unwrap();
        let mut xml = b"<?xml version=\"1.0\" encoding=\"UTF-8\"?><!--\xff-->".to_vec();
        xml.extend_from_slice(part.blob());
        part.set_blob(xml);
        let after = change_input(&Package::from_opc(opc).unwrap(), 9);
        assert_eq!(
            after.tolerance_report().iter().any(|d| matches!(
                d.defect,
                crate::Defect::Worksheet(crate::WorksheetDefect::UnsupportedEncoding)
            )),
            warning
        );
    }
}

// Authored XML must be UTF-8. Supply legacy bytes at package ingress.
fn encoded_workbook(base: &Package, sheet: &str, xml: &[u8]) -> Vec<u8> {
    use soapberry_zip::office::{ArchiveReader, StreamingArchiveWriter};
    let seed = base.to_bytes().unwrap();
    let input = ArchiveReader::new(&seed, Default::default()).unwrap();
    let mut output = StreamingArchiveWriter::new(Default::default());
    for name in input.file_names() {
        if name == sheet {
            output.write_stored(name, xml).unwrap();
        } else if name == "xl/worksheets/sheet1.xml" {
            output.write_stored(name, br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="3"><c r="A3"><v>5</v></c></row></sheetData></worksheet>"#).unwrap();
        } else {
            output
                .write_stored(name, &input.read(name).unwrap())
                .unwrap();
        }
    }
    output.finish_to_bytes().unwrap()
}

#[test]
fn source_batch_traces_declared_single_byte_formulas_without_losing_text() {
    use crate::{Address, SourceBackedWorkbook, Value, cell_values::SheetChange};

    for (signature, encoding, encoded, expected) in [
        ("", "ISO-8859-1", b"caf\xe9".as_slice(), "café"),
        ("", "windows-1252", b"\x93caf\xe9\x94 \x80", "“café” €"),
        // These Latin-1 bytes are also valid UTF-8 with a different meaning.
        ("", "iso-8859-1", b"\xc3\xa9", "Ã©"),
        // Excel follows a UTF-8 signature instead of the declared encoding.
        ("\u{feff}", "iso-8859-1", b"\xc3\xa9", "é"),
        ("\u{feff}", "US-ASCII", b"\xc3\xa9", "é"),
        ("\u{feff}", "x", b"\xc3\xa9", "é"),
        ("\u{feff}", "iso-8859-1", b"caf\xe9", "café"),
    ] {
        let base = with_cell(
            r#"><f>Sheet1!A3</f><v>5</v></c><c r="B1" t="inlineStr"><is><t>marker</t></is>"#,
        );
        let uri = &base.inner.sheets[1].part_uri;
        let part = base.opc().get_part(uri).unwrap();
        let mut xml =
            format!("{signature}<?xml version='1.0' encoding='{encoding}'?>").into_bytes();
        let (prefix, suffix) = std::str::from_utf8(part.blob())
            .unwrap()
            .split_once("marker")
            .unwrap();
        xml.extend_from_slice(prefix.as_bytes());
        xml.extend_from_slice(encoded);
        xml.extend_from_slice(suffix.as_bytes());
        let bytes = encoded_workbook(&base, "xl/worksheets/sheet2.xml", &xml);
        let book = Package::from_bytes(&bytes).unwrap();
        let mut unrelated = book.edit().unwrap();
        unrelated
            .sheet(0usize)
            .unwrap()
            .unwrap()
            .set("D2", 1)
            .unwrap();
        let unchanged = unrelated.commit().unwrap();
        assert_eq!(unchanged.package().opc().get_part(uri).unwrap().blob(), xml);
        assert!(
            !unchanged
                .package()
                .tolerance_report()
                .iter()
                .any(|d| matches!(
                    d.defect,
                    crate::Defect::Worksheet(crate::WorksheetDefect::UnsupportedEncoding)
                ))
        );
        let mut edit = book.edit().unwrap();
        edit.sheet(0usize).unwrap().unwrap().set("A3", 6).unwrap();
        let changed = edit.commit().unwrap();
        let undone = changed.package().apply(&changed.patch().inverse()).unwrap();
        assert_eq!(undone.package().to_bytes().unwrap(), bytes);
        let input = SourceBackedWorkbook::from_reader(bytes.as_slice()).unwrap();
        let sheet = input.sheet("Sheet2").unwrap().unwrap();
        assert!(
            matches!(sheet.cell("B1").unwrap().stored(), Some(Cell::Value(Value::Text(t))) if t.as_str()==expected)
        );
        let first = encoded_workbook(&Package::new().unwrap(), "xl/worksheets/sheet1.xml", &xml);
        let original = SourceBackedWorkbook::from_reader(first.as_slice()).unwrap();
        let mut single = original.edit_sheet_values("Sheet1").unwrap();
        single.set(Address::from_a1("B1").unwrap(), 9).unwrap();
        let one = single.commit().unwrap();
        let saved = one.package().to_bytes().unwrap();
        let changed = Package::from_bytes(&saved).unwrap();
        assert!(matches!(
            changed.sheet(0usize).unwrap().unwrap().cell("B1").unwrap().stored(),
            Some(Cell::Value(Value::Number(n))) if n.as_str() == "9"
        ));
        let undo = one
            .package()
            .apply_sheet_values(&one.patch().inverse())
            .unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), first);
        let batch = input
            .edit_cell_values_batch([SheetChange::set(
                "Sheet1",
                Address::from_a1("A3").unwrap(),
                6,
            )])
            .unwrap();
        let change = batch.commit().unwrap();
        let undo = change
            .package()
            .apply_cell_values(&change.patch().inverse())
            .unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), bytes);
        let result = Package::from_bytes(&change.package().to_bytes().unwrap()).unwrap();
        let sheet = result.sheet(1usize).unwrap().unwrap();
        assert!(
            matches!(sheet.cell("A1").unwrap().stored(), Some(Cell::Formula(f)) if f.cached().is_none())
        );
        assert!(
            matches!(sheet.cell("B1").unwrap().stored(), Some(Cell::Value(Value::Text(t))) if t.as_str()==expected)
        );
    }
}

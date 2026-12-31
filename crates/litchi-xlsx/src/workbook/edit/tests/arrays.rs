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
        ("ISO-8859-1", false),
    ] {
        let source = with_cell("><f>Sheet1!A3</f><v>5</v>");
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
        if encoding.starts_with("UTF-16") {
            let sheet = after.sheet(1usize).unwrap().unwrap();
            assert!(
                matches!(sheet.cell("A1").unwrap().stored(), Some(Cell::Formula(f)) if f.cached().is_none())
            );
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

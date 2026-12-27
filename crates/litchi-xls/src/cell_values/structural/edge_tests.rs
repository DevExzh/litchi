//! Excel distinguishes moving cells from references to the end of the sheet.

use super::{tests::raw_record, *};
use crate::{Builder, Package, cell_values::SemanticPatch};
use std::io::Cursor;

fn shift(rows: bool, start: u16, insert: bool) -> AxisShift {
    if rows {
        AxisShift::Rows {
            start,
            count: 1,
            insert,
        }
    } else {
        AxisShift::Columns {
            start: start.try_into().unwrap(),
            count: 1,
            insert,
        }
    }
}

fn area(rows: bool, first: u16, last: u16) -> Vec<u8> {
    let rect = if rows {
        [first, last, 1, 2]
    } else {
        [1, 2, first, last]
    };
    rect.into_iter().flat_map(u16::to_le_bytes).collect()
}

fn rules_and_links(rect: &[u8]) -> Vec<u8> {
    let list = [&[1, 0][..], rect].concat();
    let mut records = raw_record(CONDFMT, &[&[0; 4][..], rect, &list].concat());
    // DV with four empty strings and two empty formula fields.
    records.extend(raw_record(DV, &[&[0; 24][..], &list].concat()));
    records.extend(raw_record(HLINK, rect));
    records.extend(raw_record(
        HLINK_TOOLTIP,
        &[HLINK_TOOLTIP.to_le_bytes().as_slice(), rect].concat(),
    ));
    records
}

fn workbook(rect: &[u8]) -> Vec<u8> {
    let mut stream = raw_record(SUP_BOOK, &[1, 0, 1, 4]);
    stream.extend(raw_record(EXTERN_SHEET, &[1, 0, 0, 0, 0, 0, 0, 0]));
    let tokens = [&[0x3b, 0, 0][..], rect].concat();
    // Print area, filter database and a user-defined name.
    for (flags, name) in [(0x20, 6), (0x20, 13), (0, b'N')] {
        let mut lbl = vec![flags, 0, 0, 1, 11, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, name];
        lbl.extend(&tokens);
        stream.extend(raw_record(LBL, &lbl));
    }
    stream.extend(raw_record(EOF, &[]));
    stream.extend(raw_record(
        BRAI,
        &[&[1, 2, 0, 0, 0, 0, 11, 0][..], &tokens].concat(),
    ));
    stream
}

#[test]
fn dependencies_move_together_on_both_axes() {
    let edges = &mut EdgeCursor::default();
    for (rows, end) in [(true, u16::MAX), (false, 255)] {
        for (first, at, expected) in [
            (end - 2, end - 4, (end - 3, end)),
            (end - 2, end - 1, (end - 2, end)),
            (end - 2, end, (end - 2, end)),
            (0, 0, (0, end)),
            (0, end - 1, (0, end)),
        ] {
            let before = area(rows, first, end);
            let after = area(rows, expected.0, expected.1);
            let mut sheet = rules_and_links(&before);
            let mut book = workbook(&before);
            for (insert, want) in [(false, &after), (true, &before)] {
                let action = shift(rows, at, insert);
                let records = raw_records(&sheet).unwrap();
                rules::patch_rule_records(&mut sheet, &records, action, edges).unwrap();
                for record in records {
                    let data = &mut sheet[record.start + 4..record.end];
                    match record.kind {
                        HLINK => patch_hyperlink(data, action, edges).unwrap(),
                        HLINK_TOOLTIP => patch_hyperlink_tooltip(data, action, edges).unwrap(),
                        _ => {},
                    }
                }
                assert_eq!(sheet, rules_and_links(want));
                patch_workbook_dependencies(&mut book, 0, &SourceLimits::default(), action, edges)
                    .unwrap();
                assert_eq!(book, workbook(want));
            }
        }
    }
}

#[test]
fn merges_and_comments_follow_their_cells() {
    let edges = &mut EdgeCursor::default();
    for (rows, end) in [(true, u16::MAX), (false, 255)] {
        let mut note = if rows { [end, 4] } else { [4, end] }
            .map(u16::to_le_bytes)
            .concat();
        patch_note(&mut note, shift(rows, end - 3, false)).unwrap();
        let at = if rows { 0 } else { 2 };
        assert_eq!(&note[at..at + 2], &(end - 1).to_le_bytes());

        let merged = |first, last| [&[1, 0][..], &area(rows, first, last)].concat();
        let mut data = merged(end - 1, end);
        patch_merged_cells(&mut data, shift(rows, end - 3, false), edges).unwrap();
        assert_eq!(data, merged(end - 2, end - 1));
        patch_merged_cells(&mut data, shift(rows, end - 3, true), edges).unwrap();
        assert_eq!(data, merged(end - 1, end));
        let error = patch_merged_cells(&mut data, shift(rows, end - 3, true), edges).unwrap_err();
        assert!(
            error
                .to_string()
                .contains("insertion would push a merged range outside the worksheet"),
            "{error}"
        );

        // The last two cells in a single line lose their merge in Excel.
        // Reinserting an empty line cannot reconstruct the removed record.
        let mut pair = merged(end - 1, end);
        let other = if rows { 8 } else { 4 };
        pair[other..other + 2].copy_from_slice(&1u16.to_le_bytes());
        let error = patch_merged_cells(&mut pair, shift(rows, end, false), edges).unwrap_err();
        assert!(error.to_string().contains("merged range"), "{error}");

        let mut data = merged(end - 2, end);
        for at in [end - 1, end] {
            patch_merged_cells(&mut data, shift(rows, at, false), edges).unwrap();
            assert_eq!(data, merged(end - 2, end));
        }
    }
}

#[test]
fn stored_inverse_restores_merges_and_formula_ranges() {
    for (rows, end) in [(true, u16::MAX), (false, 255)] {
        for gap in 0..=2 {
            let mut b = Builder::new();
            let sheet = b.add_worksheet("Data").unwrap();
            if rows {
                b.merge_cells(sheet, 65533 - u32::from(gap), 65535 - u32::from(gap), 1, 2)
                    .unwrap();
                b.write_formula(sheet, 0, 0, "SUM(B65534:C65536)").unwrap();
            } else {
                b.merge_cells(sheet, 1, 2, 253 - gap, 255 - gap).unwrap();
                b.write_formula(sheet, 0, 0, "SUM(IT2:IV3)").unwrap();
            }
            let mut bytes = Cursor::new(Vec::new());
            b.build().unwrap().write_to(&mut bytes).unwrap();
            let source = Package::from_bytes(bytes.get_ref()).unwrap();
            let mut edit = source.edit().unwrap();
            let at = end - 6;
            match (rows, gap > 0) {
                (true, true) => edit.insert_rows(0, at, 1),
                (true, false) => edit.delete_rows(0, at, 1),
                (false, true) => edit.insert_columns(0, at as u8, 1),
                (false, false) => edit.delete_columns(0, at as u8, 1),
            }
            .unwrap();
            let commit = edit.commit().unwrap();
            let inverse = commit.patch().inverse();
            let after = commit.package();
            let restored = after.apply(&inverse).unwrap();
            assert!(restored.package().to_bytes().unwrap() == *bytes.get_ref());
            let wire = inverse.semantic().to_deterministic_json().unwrap();
            let patch = SemanticPatch::from_deterministic_json(&wire).unwrap();
            let restored = after.apply_semantic(&patch).unwrap();
            assert!(
                restored.package().cell_values().unwrap().workbook_stream()
                    == source.cell_values().unwrap().workbook_stream(),
                "{rows} {gap}"
            );
        }
    }
}

#[test]
fn only_the_stored_inverse_can_put_back_lines_inside_an_edge_merge() {
    for (rows, end) in [(true, u16::MAX), (false, 255)] {
        let make = |width: u16| {
            let mut b = Builder::new();
            let sheet = b.add_worksheet("Data").unwrap();
            if width != 0 {
                if rows {
                    b.merge_cells(sheet, 65533, 65535, 1, width).unwrap();
                } else {
                    b.merge_cells(sheet, 1, u32::from(width), 253, 255).unwrap();
                }
            }
            let line = if width != 0 { end } else { end - 1 };
            if rows {
                b.write_number(sheet, u32::from(line), 4, 1.).unwrap();
            } else {
                b.write_number(sheet, 4, line, 1.).unwrap();
            }
            let mut bytes = Cursor::new(Vec::new());
            b.build().unwrap().write_to(&mut bytes).unwrap();
            Package::from_bytes(bytes.get_ref()).unwrap()
        };
        let book = make(2);
        let mut edit = book.edit().unwrap();
        let at = end - 1;
        let insert = |book: &Package| {
            let mut edit = book.edit().unwrap();
            if rows {
                edit.insert_rows(0, at, 1)?;
            } else {
                edit.insert_columns(0, at as u8, 1)?;
            }
            edit.commit()
        };
        let err = insert(&book).unwrap_err();
        assert!(err.to_string().contains("merged range"), "{err}");
        let forward = insert(&make(0)).unwrap();
        let err = book.apply_semantic(forward.patch().semantic()).unwrap_err();
        assert!(err.to_string().contains("merged range"), "{err}");
        if rows {
            edit.delete_rows(0, at, 1)
        } else {
            edit.delete_columns(0, at as u8, 1)
        }
        .unwrap();
        let commit = edit.commit().unwrap();
        let wire = commit
            .patch()
            .inverse()
            .semantic()
            .to_deterministic_json()
            .unwrap();
        let patch = SemanticPatch::from_deterministic_json(&wire).unwrap();
        let other = make(3);
        let err = other.apply_semantic(&patch).unwrap_err();
        assert!(err.to_string().contains("merged range"), "{err}");
        let undone = commit.package().apply_semantic(&patch).unwrap();
        assert!(
            undone.package().cell_values().unwrap().workbook_stream()
                == book.cell_values().unwrap().workbook_stream()
        );
    }
}

#[test]
fn insertion_inside_a_merge_that_reaches_the_edge_is_reversible() {
    for rows in [true, false] {
        let mut b = Builder::new();
        let sheet = b.add_worksheet("Data").unwrap();
        if rows {
            b.merge_cells(sheet, 65532, 65534, 1, 2).unwrap();
        } else {
            b.merge_cells(sheet, 1, 2, 252, 254).unwrap();
        }
        let source = Package::from_bytes(&b.build().unwrap().to_bytes().unwrap()).unwrap();
        let mut edit = source.edit().unwrap();
        if rows {
            edit.insert_rows(0, 65533, 1)
        } else {
            edit.insert_columns(0, 253, 1)
        }
        .unwrap();
        let commit = edit.commit().unwrap();
        let wire = commit
            .patch()
            .inverse()
            .semantic()
            .to_deterministic_json()
            .unwrap();
        let undo = SemanticPatch::from_deterministic_json(&wire).unwrap();
        let restored = commit.package().apply_semantic(&undo).unwrap();
        assert!(
            restored.package().cell_values().unwrap().workbook_stream()
                == source.cell_values().unwrap().workbook_stream()
        );
        let redo = restored
            .package()
            .apply_semantic(restored.patch().inverse().semantic())
            .unwrap();
        assert!(
            redo.package().cell_values().unwrap().workbook_stream()
                == commit.package().cell_values().unwrap().workbook_stream()
        );
    }
}

#[test]
fn axis_patches_without_edge_fields_still_apply() {
    let mut b = Builder::new();
    let sheet = b.add_worksheet("Data").unwrap();
    b.write_number(sheet, 8, 8, 1.).unwrap();
    let source = Package::from_bytes(&b.build().unwrap().to_bytes().unwrap()).unwrap();
    for axis in ["rows", "columns"] {
        let wire=concat!(
            r#"{"format":"litchi-xls.cell-values","forward_blobs":[],"operations":[{"#,
            r#""forward":{"op":"rows.insert","preconditions":{"sheet_name":"Data"},"target":"sheet/0/rows/2","value":{"count":1}},"#,
            r#""inverse":{"op":"rows.delete","preconditions":{"sheet_name":"Data"},"target":"sheet/0/rows/2","value":{"count":1}}}],"#,
            r#""reverse_blobs":[],"version":1}"#
        ).replace("rows",axis);
        let patch = SemanticPatch::from_deterministic_json(wire.as_bytes()).unwrap();
        let commit = source.apply_semantic(&patch).unwrap();
        assert_eq!(
            commit.patch().semantic().to_deterministic_json().unwrap(),
            wire.as_bytes()
        );
        let undone = commit.package().apply_semantic(&patch.inverse()).unwrap();
        assert!(
            undone.package().cell_values().unwrap().workbook_stream()
                == source.cell_values().unwrap().workbook_stream()
        );
    }
}

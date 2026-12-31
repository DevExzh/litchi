//! Compatibility of saved workbook operations with their exact package images.

use litchi_core::Position;
use litchi_xlsb::Package;
use litchi_xlsb::cell_values::{TransferLimits, structure::Patch};
use litchi_xlsb::raw::Limits;
use litchi_xlsb::sheet::{Selector, State};

fn decode(bytes: &[u8]) -> Patch {
    Patch::from_bytes(bytes, TransferLimits::DEFAULT, Limits::DEFAULT).unwrap()
}

fn saved(patch: &Patch) -> Patch {
    let bytes = patch.to_bytes(TransferLimits::DEFAULT).unwrap();
    let decoded = decode(&bytes);
    assert_eq!(decoded.before(), patch.before());
    assert_eq!(decoded.after(), patch.after());
    decoded
}

fn round_trip(patch: &Patch) {
    let base = Package::from_bytes(patch.before()).unwrap();
    let changed = base.apply(&saved(patch)).unwrap().into_package();
    assert_eq!(changed.to_bytes().unwrap(), patch.after());
    let restored = changed
        .apply(&saved(&patch.inverse()))
        .unwrap()
        .into_package();
    assert_eq!(restored.to_bytes().unwrap(), patch.before());
    let redo = restored.apply(&saved(patch)).unwrap().into_package();
    assert_eq!(redo.to_bytes().unwrap(), patch.after());
}

macro_rules! previous {
    ($case:ident, $file:literal) => {
        #[test]
        fn $case() {
            let wire = include_bytes!(concat!(
                "../../../test-data/ooxml/xlsb/patches/",
                $file,
                ".patch"
            ));
            let patch = decode(wire);
            assert_eq!(
                patch.to_bytes(TransferLimits::DEFAULT).unwrap(),
                wire.as_slice()
            );
            round_trip(&patch);
            let merged = patch.merge_three_way(&patch).unwrap();
            assert_eq!(merged.patch().unwrap().after(), patch.after());
        }
    };
}

previous!(rotate_formula_sheets, "rotate-formula-sheets");
previous!(exchange_formatted_sheets, "exchange-formatted-sheets");
previous!(remove_detail, "remove-detail");
previous!(remove_range_end, "remove-range-end");
previous!(earlier_rotation, "rotate-range");
previous!(earlier_removal, "remove-range-start");
previous!(earlier_insertion, "insert-before-summary");

fn rejects_old_tag(patch: &Patch, old: u8) {
    round_trip(patch);
    let mut wire = patch.to_bytes(TransferLimits::DEFAULT).unwrap();
    let index = 32 + patch.before().len() + patch.after().len();
    assert_ne!(wire[index], old);
    wire[index] = old;
    assert!(Patch::from_bytes(&wire, TransferLimits::DEFAULT, Limits::DEFAULT).is_err());
}

#[test]
fn current_sheet_edits_need_their_own_replay_semantics() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/ooxml/xlsb/line-edit-formulas.xlsb"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.reorder_sheets(&[1usize, 2, 0, 3].map(Selector::from))
        .unwrap();
    rejects_old_tag(edit.commit().unwrap().patch(), 8);

    let mut edit = source.edit().unwrap();
    edit.insert_sheet(Position::new(1), "Inside".to_owned(), State::Visible)
        .unwrap();
    rejects_old_tag(edit.commit().unwrap().patch(), 9);

    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/workbook-display/formatted-sheets.xlsb"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet(1usize).unwrap();
    rejects_old_tag(edit.commit().unwrap().patch(), 10);

    let mut edit = source.edit().unwrap();
    edit.move_sheet(Position::new(0), Position::new(1)).unwrap();
    round_trip(edit.commit().unwrap().patch());
}

#[test]
fn old_tags_cannot_authorize_new_edits_even_with_recalculation_already_set() {
    use litchi_core::sheet::CellValue;
    use litchi_xlsb::{Builder, builder::Worksheet, calc::Opts};

    let mut builder = Builder::new();
    builder
        .calc_mut()
        .set_opt(Opts::FULL_ON_LOAD, true)
        .unwrap();
    builder.add_worksheet(Worksheet::new("Alpha"));
    builder.add_worksheet(Worksheet::new("Beta"));
    let mut calc = Worksheet::new("Calc");
    calc.set_cell(
        0,
        0,
        CellValue::Formula {
            formula: "SUM(Alpha:Beta!A1)+Alpha!A1".into(),
            cached_value: None,
            is_array: false,
            array_range: None,
        },
    );
    builder.add_worksheet(calc);
    let source = builder.build().unwrap();

    let mut edit = source.edit().unwrap();
    edit.reorder_sheets(&[0usize, 2, 1].map(Selector::from))
        .unwrap();
    rejects_old_tag(edit.commit().unwrap().patch(), 8);
    let mut edit = source.edit().unwrap();
    edit.insert_sheet(Position::new(1), "Inside".to_owned(), State::Visible)
        .unwrap();
    rejects_old_tag(edit.commit().unwrap().patch(), 9);
    let mut edit = source.edit().unwrap();
    edit.remove_sheet(0usize).unwrap();
    rejects_old_tag(edit.commit().unwrap().patch(), 10);
}

#[test]
fn old_name_deletions_cannot_rebase_operands_in_worksheet_rules() {
    use litchi_xlsb::{Builder, Validation, builder::Worksheet, named_ranges::Definition};

    let mut sheet = Worksheet::new("Data");
    let mut validation = Validation::new(7, "C1".into());
    validation.formula1 = Some("Later".into());
    sheet.add_data_validation(validation);
    let mut builder = Builder::new();
    builder.add_worksheet(sheet);
    for name in ["First", "Later"] {
        builder.add_named_range(
            Definition::new(name.to_owned(), None)
                .with_formula(Definition::area3d_formula(0, 0, 1, 0, 1).unwrap()),
        );
    }
    let mut edit = builder.build().unwrap().edit().unwrap();
    edit.remove_defined_name("First", None).unwrap();
    rejects_old_tag(edit.commit().unwrap().patch(), 12);
}

#[test]
fn a_saved_plain_name_deletion_keeps_its_original_encoding() {
    let mut edit = Package::new().unwrap().edit().unwrap();
    edit.set_defined_name(
        "Example",
        None,
        0,
        litchi_xlsb::formula::Range::new(0, 0, 1, 1).unwrap(),
    )
    .unwrap();
    let named = edit.commit().unwrap();
    let mut edit = named.package().edit().unwrap();
    edit.remove_defined_name("Example", None).unwrap();
    let deleted = edit.commit().unwrap();
    let patch = deleted.patch();
    let mut bytes = patch.to_bytes(TransferLimits::DEFAULT).unwrap();
    let index = 32 + patch.before().len() + patch.after().len();
    assert_eq!(bytes[index], 17);
    bytes[index] = 12;
    let original = decode(&bytes);
    assert_eq!(original.to_bytes(TransferLimits::DEFAULT).unwrap(), bytes);
    round_trip(&original);
}

previous!(rename_with_formula_readers, "rename-with-readers");
previous!(retarget_with_formula_readers, "retarget-with-readers");

#[test]
fn a_saved_result_does_not_authorize_different_operations() {
    let mut wire =
        include_bytes!("../../../test-data/ooxml/xlsb/patches/rename-with-readers.patch").to_vec();
    assert!(wire.ends_with(b"Two"));
    *wire.last_mut().unwrap() = b'x';
    assert!(Patch::from_bytes(&wire, TransferLimits::DEFAULT, Limits::DEFAULT).is_err());
}

#[test]
fn an_earlier_query_removal_replays_with_the_original_string_table() {
    let source = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-connections.xlsb"
    ))
    .unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("Sheet1").unwrap();
    let commit = edit.commit().unwrap();
    let patch = commit.patch();
    round_trip(patch);
    let mut wire = patch.to_bytes(TransferLimits::DEFAULT).unwrap();
    let start = 32 + patch.before().len();
    let end = start + patch.after().len();
    wire[end] = 16;
    assert!(Patch::from_bytes(&wire, TransferLimits::DEFAULT, Limits::DEFAULT).is_err());
    // The older operation already removed the query and its connection.
    // Its surviving cells still used the first shared-string indexes.
    let uri = litchi_opc::PackURI::new("/xl/sharedStrings.bin").unwrap();
    let mut previous = commit.package().opc_package().clone();
    previous
        .get_part_mut(&uri)
        .unwrap()
        .set_blob(source.opc_package().get_part(&uri).unwrap().blob().to_vec());
    let previous = Package::from_opc(previous).unwrap().to_bytes().unwrap();
    wire[16..24].copy_from_slice(&(previous.len() as u64).to_le_bytes());
    wire.splice(start..end, previous);
    round_trip(&decode(&wire));
}

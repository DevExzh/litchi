//! Defined-name operands across sheet deletion.

use super::{
    Builder, CellValue, NamedRange, Records, builder, kind, named_range_scopes, sheet_part,
};
use litchi_opc::Part as _;

#[test]
fn referenced_local_names_survive_unused_names_and_later_operands_shift_once() {
    let mut builder = Builder::new();
    builder.add_worksheet(builder::Worksheet::new("Old"));
    let mut keep = builder::Worksheet::new("Keep");
    for (col, index) in [(0, 2), (1, 4)] {
        keep.set_cell_formula_binary(
            0,
            col,
            CellValue::Float(42.0),
            litchi_xlsb::ParsedFormula {
                rgce: vec![0x43, index, 0, 0, 0],
                rgcb: Vec::new(),
            },
            false,
            0,
        );
    }
    let mut validation = litchi_xlsb::Validation::new(7, "C1".into());
    validation.formula1 = Some("Later".into());
    keep.add_data_validation(validation);
    builder.add_worksheet(keep);
    for (name, scope) in [
        ("Unused", Some(0)),
        ("Local", Some(0)),
        ("Another", Some(0)),
        ("Later", None),
    ] {
        builder.add_named_range(NamedRange::new(name.to_owned(), scope).with_formula(vec![
            litchi_xlsb::ptg_types::PTG_INT,
            42,
            0,
        ]));
    }
    let source = builder.build().unwrap();
    let mut edit = source.edit().unwrap();
    edit.remove_sheet("Old").unwrap();
    let commit = edit.commit().unwrap();
    let after = commit.package();
    assert_eq!(
        named_range_scopes(after),
        [
            ("Local".to_owned(), u32::MAX),
            ("Later".to_owned(), u32::MAX)
        ]
    );
    let stream = after
        .opc_package()
        .get_part(&sheet_part(after, "Keep"))
        .unwrap()
        .blob();
    let mut operands = Vec::new();
    for record in Records::new(stream, litchi_xlsb::raw::Limits::DEFAULT) {
        let record = record.unwrap();
        if matches!(record.kind(), kind::FMLA_NUM | kind::D_VAL) {
            let p = record.payload();
            let offset = if record.kind() == kind::FMLA_NUM {
                22
            } else {
                44
            };
            operands.push(u32::from_le_bytes(
                p[offset + 1..offset + 5].try_into().unwrap(),
            ));
        }
    }
    assert_eq!(operands, [1, 2, 2]);
    let undo = after.apply(&commit.patch().inverse()).unwrap();
    assert_eq!(
        undo.package().to_bytes().unwrap(),
        source.to_bytes().unwrap()
    );
}

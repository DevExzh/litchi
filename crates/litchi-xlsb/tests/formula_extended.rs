use litchi_core::sheet::CellValue;
use litchi_xlsb::formula::{
    ExternalTableReference, Parser, TableColumns, TableDataType, TableNamedColumns, TableReference,
    TableRowType, Token,
};
use litchi_xlsb::package::{
    Cell as PackageCell, FormulaOpacityReason as PackageFormulaOpacityReason,
    FormulaResolutionStatus as PackageFormulaResolutionStatus,
};
use litchi_xlsb::{Cell, FormulaOpacityReason, FormulaResolutionStatus};

fn utf16(value: &str) -> Vec<u8> {
    value.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

#[test]
fn parses_resident_and_nonresident_ptg_list() {
    let resident = [
        0x18, 0x19, 0x02, 0x00, 0x1A, 0x00, 0x07, 0x00, 0x00, 0x00, 0x01, 0x00, 0x03, 0x00,
    ];
    assert_eq!(
        Parser::new(&resident, litchi_xlsb::raw::Limits::DEFAULT)
            .parse()
            .unwrap(),
        vec![Token::TableReference(TableReference {
            sheet_index: 2,
            row_type: Some(TableRowType::DataAndHeaders),
            columns: Some(TableColumns::Range { first: 1, last: 3 }),
            square_bracket_space: false,
            comma_space: false,
            data_type: TableDataType::Reference,
            invalid: false,
            list_index: Some(7),
            external: None,
        })]
    );

    let token = [0x18, 0x19, 0x04, 0x00, 0x00, 0x20, 0, 0, 0, 0, 0, 0, 0, 0];
    let mut extra = vec![1, 0x06, 0x00, 5, 0];
    extra.extend(utf16("Sales"));
    extra.extend([0, 0, 2]);
    for (not_last, name) in [(1, "From"), (0, "To")] {
        extra.push(not_last);
        extra.extend([2, 0]);
        extra.extend((name.encode_utf16().count() as u32).to_le_bytes());
        extra.extend(utf16(name));
    }
    let parsed = Parser::with_extra(&token, &extra, litchi_xlsb::raw::Limits::DEFAULT)
        .parse()
        .unwrap();
    assert_eq!(
        parsed,
        vec![Token::TableReference(TableReference {
            sheet_index: 4,
            row_type: None,
            columns: None,
            square_bracket_space: false,
            comma_space: false,
            data_type: TableDataType::Reference,
            invalid: false,
            list_index: None,
            external: Some(ExternalTableReference {
                table: "Sales".into(),
                row_type: TableRowType::DataAndHeaders,
                columns: TableNamedColumns::Range {
                    first: "From".into(),
                    last: "To".into()
                },
            }),
        })]
    );
    let (written_token, written_extra) = parsed[0]
        .to_extended_binary(litchi_xlsb::raw::Limits::DEFAULT)
        .unwrap();
    assert_eq!(
        Parser::with_extra(
            &written_token,
            &written_extra,
            litchi_xlsb::raw::Limits::DEFAULT
        )
        .parse()
        .unwrap(),
        parsed
    );
}

#[test]
fn parses_ptg_sx_name_and_rejects_invalid_selectors() {
    assert_eq!(
        Parser::new(&[0x18, 0x1D, 5, 0, 0, 0], litchi_xlsb::raw::Limits::DEFAULT)
            .parse()
            .unwrap(),
        vec![Token::PivotName(5)]
    );
    let pivot = Token::PivotName(5);
    let (token, extra) = pivot
        .to_extended_binary(litchi_xlsb::raw::Limits::DEFAULT)
        .unwrap();
    assert!(extra.is_empty());
    assert_eq!(
        Parser::new(&token, litchi_xlsb::raw::Limits::DEFAULT)
            .parse()
            .unwrap(),
        vec![pivot]
    );
    for malformed in [
        vec![0x18, 0x20],
        vec![0x18, 0x19, 0, 0, 0, 0x0c, 1, 0, 0, 0, 0, 0, 0, 0],
        vec![0x18, 0x19, 0, 0, 3, 0, 1, 0, 0, 0, 0, 0, 0, 0],
    ] {
        assert!(
            Parser::new(&malformed, litchi_xlsb::raw::Limits::DEFAULT)
                .parse()
                .is_err()
        );
    }
}

fn assert_formula_metadata_derives<T>()
where
    T: std::fmt::Debug + Clone + Copy + Eq + std::hash::Hash,
{
}

#[test]
fn public_cell_formula_metadata_reexports_are_usable() {
    assert_formula_metadata_derives::<FormulaOpacityReason>();
    assert_formula_metadata_derives::<FormulaResolutionStatus>();
    assert_formula_metadata_derives::<PackageFormulaOpacityReason>();
    assert_formula_metadata_derives::<PackageFormulaResolutionStatus>();

    let cached_value = CellValue::Float(2.0);
    let value = CellValue::Formula {
        formula: "1+1".to_string(),
        cached_value: Some(Box::new(cached_value.clone())),
        is_array: false,
        array_range: None,
    };
    let root_cell = Cell::new_formula(0, 0, value.clone());
    let package_cell = PackageCell::new_formula(0, 0, value);

    assert_eq!(
        root_cell.formula_resolution_status(),
        Some(FormulaResolutionStatus::Resolved)
    );
    assert_eq!(
        package_cell.formula_resolution_status(),
        Some(PackageFormulaResolutionStatus::Resolved)
    );
    assert_eq!(root_cell.cached_value(), Some(&cached_value));
    assert_eq!(package_cell.cached_value(), Some(&cached_value));
    assert!(root_cell.formula_bytes().is_none());
    assert!(package_cell.formula_bytes().is_none());
    assert!(root_cell.raw_formula_bytes().is_none());
    assert!(package_cell.raw_formula_bytes().is_none());
    assert_eq!(
        FormulaResolutionStatus::Opaque(FormulaOpacityReason::Unvalidated),
        PackageFormulaResolutionStatus::Opaque(PackageFormulaOpacityReason::Unvalidated)
    );
}

#[test]
fn ignores_unused_payload_bits_but_validates_defined_fields() {
    use litchi_xlsb::raw::Limits;
    let limits = Limits::DEFAULT;
    let mut list = [0x18, 0x19, 0, 0, 0, 0x20, 0, 0, 0, 0, 0, 0, 0, 0];
    // A nonresident table T, column X, with a single SxOs.
    let mut extra = [
        1, 0, 0, 1, 0, b'T', 0, 0, 0, 1, 0, 2, 0, 1, 0, 0, 0, b'X', 0,
    ];
    let expected = Parser::with_extra(&list, &extra, limits).parse().unwrap();
    list[5] |= 0xc0;
    extra[1] |= 0xe0;
    extra[2] = 0xff;
    extra[7..9].fill(0xff);
    assert_eq!(
        Parser::with_extra(&list, &extra, limits).parse().unwrap(),
        expected
    );
    extra[11] = 0;
    assert!(Parser::with_extra(&list, &extra, limits).parse().is_err());

    let mut array = [0; 15];
    array[0] = 0x60;
    let mut values = [1, 0, 0, 0, 1, 0, 0, 0, 4, 0x17, 0, 0, 0];
    let expected = Parser::with_extra(&array, &values, limits).parse().unwrap();
    values[10..].fill(0xff);
    assert_eq!(
        Parser::with_extra(&array, &values, limits).parse().unwrap(),
        expected
    );
    values[9] = 0xff;
    assert!(Parser::with_extra(&array, &values, limits).parse().is_err());
}

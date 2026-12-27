use super::*;
use crate::package::formula::Context;
use crate::raw::Encoder;

#[test]
fn test_serialize_list_validation() {
    let dv = Validation {
        validation_type: 3, // list
        operator: 0,
        formula1: Some("Item1,Item2,Item3".to_string()),
        formula2: None,
        formula1_binary: None,
        formula2_binary: None,
        allow_blank: true,
        show_dropdown: true,
        show_input_message: false,
        show_error_message: true,
        error_style: 0,
        ime_mode: 0,
        string_list: true,
        list_formula: None,
        input_title: None,
        input_text: None,
        error_title: None,
        error_text: None,
        cell_ranges: "A1:A10".to_string(),
        record_kind: Default::default(),
    };

    let payload = serialize_data_validation(&dv, crate::raw::Limits::DEFAULT).unwrap();
    // flags at offset 0 should have type=3, allow_blank, string_list, show_error
    let flags = u32::from_le_bytes(payload[0..4].try_into().unwrap());
    assert_eq!(flags & 0x0F, 3); // type = list
    assert_ne!(flags & 0x0080, 0); // string list
    assert_ne!(flags & 0x0100, 0); // allow blank
    assert_eq!(flags & 0x0200, 0); // show dropdown (not suppressed)
    assert_ne!(flags & 0x0008_0000, 0); // show error
}

#[test]
fn test_serialize_whole_number_validation() {
    let dv = Validation {
        validation_type: 1, // whole number
        operator: 2,        // greater than
        formula1: Some("10".to_string()),
        formula2: None,
        formula1_binary: None,
        formula2_binary: None,
        allow_blank: false,
        show_dropdown: false,
        show_input_message: true,
        show_error_message: false,
        error_style: 1, // warning
        ime_mode: 0,
        string_list: false,
        list_formula: None,
        input_title: Some("Input Title".to_string()),
        input_text: Some("Enter a number".to_string()),
        error_title: Some("Error".to_string()),
        error_text: Some("Must be > 10".to_string()),
        cell_ranges: "B1:B20".to_string(),
        record_kind: Default::default(),
    };

    let payload = serialize_data_validation(&dv, crate::raw::Limits::DEFAULT).unwrap();
    let flags = u32::from_le_bytes(payload[0..4].try_into().unwrap());
    assert_eq!(flags & 0x0F, 1); // type = whole number
    assert_eq!((flags >> 4) & 0x07, 1); // error style = warning
    assert_eq!(flags & 0x0100, 0); // allow blank = false
}

#[test]
fn test_serialize_decimal_validation() {
    let dv = Validation {
        validation_type: 2, // decimal
        operator: 4,        // between
        formula1: Some("0.0".to_string()),
        formula2: None,
        formula1_binary: None,
        formula2_binary: None,
        allow_blank: true,
        show_dropdown: false,
        show_input_message: false,
        show_error_message: true,
        error_style: 0,
        ime_mode: 0,
        string_list: false,
        list_formula: None,
        input_title: None,
        input_text: None,
        error_title: None,
        error_text: None,
        cell_ranges: "C1:C10".to_string(),
        record_kind: Default::default(),
    };

    let payload = serialize_data_validation(&dv, crate::raw::Limits::DEFAULT).unwrap();
    let flags = u32::from_le_bytes(payload[0..4].try_into().unwrap());
    assert_eq!(flags & 0x0F, 2); // type = decimal
    assert_eq!((flags >> 20) & 0x0F, 4); // operator = between
}

#[test]
fn test_serialize_date_validation() {
    let dv = Validation {
        validation_type: 4, // date
        operator: 3,        // less than
        formula1: Some("2024-01-01".to_string()),
        formula2: None,
        formula1_binary: None,
        formula2_binary: None,
        allow_blank: true,
        show_dropdown: false,
        show_input_message: false,
        show_error_message: true,
        error_style: 0,
        ime_mode: 0,
        string_list: false,
        list_formula: None,
        input_title: None,
        input_text: None,
        error_title: None,
        error_text: None,
        cell_ranges: "D1:D10".to_string(),
        record_kind: Default::default(),
    };

    let payload = serialize_data_validation(&dv, crate::raw::Limits::DEFAULT).unwrap();
    let flags = u32::from_le_bytes(payload[0..4].try_into().unwrap());
    assert_eq!(flags & 0x0F, 4); // type = date
}

#[test]
fn test_write_data_validations_empty() {
    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let validations: Vec<Validation> = vec![];

    let result = write_data_validations(
        &mut writer,
        &validations,
        RecordKind::Classic,
        Settings::default(),
    );
    assert!(result.is_ok());
    assert!(buffer.is_empty()); // No records written for empty list
}

#[test]
fn test_write_data_validations_single() {
    let mut buffer = Vec::new();
    let mut writer = Encoder::new(&mut buffer, crate::raw::Limits::DEFAULT);
    let validations = vec![Validation {
        validation_type: 3, // list
        operator: 0,
        formula1: Some("Yes,No".to_string()),
        formula2: None,
        formula1_binary: None,
        formula2_binary: None,
        allow_blank: true,
        show_dropdown: true,
        show_input_message: false,
        show_error_message: true,
        error_style: 0,
        ime_mode: 0,
        string_list: true,
        list_formula: None,
        input_title: None,
        input_text: None,
        error_title: None,
        error_text: None,
        cell_ranges: "A1:A10".to_string(),
        record_kind: Default::default(),
    }];

    let result = write_data_validations(
        &mut writer,
        &validations,
        RecordKind::Classic,
        Settings::default(),
    );
    assert!(result.is_ok());
    assert!(!buffer.is_empty());
}

#[test]
fn test_build_ptg_for_value_integer() {
    let mut ptg = Vec::new();
    build_ptg_for_value("42", &mut ptg);
    assert_eq!(ptg.len(), 3); // opcode(1) + u16(2)
    assert_eq!(ptg[0], 0x1E); // PtgInt opcode
    assert_eq!(u16::from_le_bytes([ptg[1], ptg[2]]), 42);
}

#[test]
fn test_build_ptg_for_value_float() {
    let mut ptg = Vec::new();
    build_ptg_for_value("3.14159", &mut ptg);
    assert_eq!(ptg.len(), 9); // opcode(1) + f64(8)
    assert_eq!(ptg[0], 0x1F); // PtgNum opcode
}

#[test]
fn test_build_ptg_for_value_string() {
    let mut ptg = Vec::new();
    build_ptg_for_value("Hello", &mut ptg);
    assert_eq!(ptg[0], 0x17); // PtgStr opcode
}

#[test]
fn test_build_ptg_for_value_quoted_string() {
    let mut ptg = Vec::new();
    build_ptg_for_value("\"Test Value\"", &mut ptg);
    assert_eq!(ptg[0], 0x17); // PtgStr opcode
}

#[test]
fn test_write_biff12_formula_empty() {
    let mut buf = Vec::new();
    write_biff12_formula(
        &mut buf,
        CellRange::new(0, 0, 0, 0),
        None,
        None,
        false,
        false,
        false,
    )
    .unwrap();
    assert_eq!(buf.len(), 8); // cb_ptg(4) + cb_adddata(4) both zeros
    assert_eq!(i32::from_le_bytes(buf[0..4].try_into().unwrap()), 0);
    assert_eq!(i32::from_le_bytes(buf[4..8].try_into().unwrap()), 0);
}

#[test]
fn test_write_biff12_formula_with_equals() {
    let mut buf = Vec::new();
    write_biff12_formula(
        &mut buf,
        CellRange::new(0, 0, 0, 0),
        None,
        Some("=A1+B1"),
        false,
        false,
        false,
    )
    .unwrap();
    // Should strip leading '=' and write as string
    assert!(!buf.is_empty());
}

#[test]
fn test_write_biff12_formula_number() {
    let mut buf = Vec::new();
    write_biff12_formula(
        &mut buf,
        CellRange::new(0, 0, 0, 0),
        None,
        Some("100"),
        false,
        false,
        false,
    )
    .unwrap();
    assert!(!buf.is_empty());
}

#[test]
fn test_write_xl_wide_string() {
    let mut buf = Vec::new();
    write_xl_wide_string(&mut buf, "Test", crate::raw::Limits::DEFAULT).unwrap();
    assert!(!buf.is_empty());

    let char_count = u32::from_le_bytes(buf[0..4].try_into().unwrap());
    assert_eq!(char_count, 4); // "Test" has 4 chars
}

#[test]
fn test_write_xl_wide_string_empty() {
    let mut buf = Vec::new();
    write_xl_wide_string(&mut buf, "", crate::raw::Limits::DEFAULT).unwrap();
    assert_eq!(buf.len(), 4); // Just the char count (0)
    assert_eq!(u32::from_le_bytes(buf[0..4].try_into().unwrap()), 0);
}

#[test]
fn raw_limits_bound_writer_strings_and_payloads() {
    let mut buf = Vec::new();
    assert!(matches!(
        write_xl_wide_string(&mut buf, "ab", crate::raw::Limits::new(1024, 1)),
        Err(Error::Wire(crate::raw::Error::StringLimit { .. }))
    ));

    let mut rule = Validation::new(1, "A1".to_owned());
    rule.error_text = Some("message".to_owned());
    assert!(matches!(
        serialize_data_validation(&rule, crate::raw::Limits::new(8, 1024)),
        Err(Error::Wire(crate::raw::Error::PayloadLimit { .. }))
    ));
}

#[test]
fn classic_payload_parses_with_binary_formula_and_nullable_strings() {
    let mut rule = Validation::new(1, "A1:A4 C1 Z2:AA3 XFD1048576".to_string());
    rule.operator = 0;
    rule.formula1 = Some("1".to_string());
    rule.formula2 = Some("4".to_string());
    rule.ime_mode = 5;
    rule.error_title = Some(String::new());
    validate_rule(&rule).unwrap();
    let payload = serialize_data_validation(&rule, crate::raw::Limits::DEFAULT).unwrap();
    let parsed = Validation::parse_classic(
        &payload,
        None,
        &Context::default(),
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();

    assert_eq!(parsed.cell_ranges, "A1:A4 C1 Z2:AA3 XFD1048576");
    assert_eq!(parsed.formula1.as_deref(), Some("1"));
    assert_eq!(parsed.formula2.as_deref(), Some("4"));
    assert!(parsed.formula1_binary.is_some());
    assert_eq!(parsed.error_title.as_deref(), Some(""));
    assert_eq!(parsed.error_text, None);
    assert_eq!(parsed.ime_mode, 5);
}

#[test]
fn extension14_payload_parses_frt_ranges_and_formulas() {
    let mut rule = Validation::new(7, "B2:B12 D2:D12".to_string());
    rule.formula1 = Some("B2>0".to_string());
    rule.record_kind = RecordKind::Extension14;
    validate_rule(&rule).unwrap();
    let payload = serialize_extension14_validation(&rule, crate::raw::Limits::DEFAULT).unwrap();
    let parsed =
        Validation::parse_extension14(&payload, &Context::default(), crate::raw::Limits::DEFAULT)
            .unwrap();

    assert_eq!(parsed.record_kind, RecordKind::Extension14);
    assert_eq!(parsed.cell_ranges, "B2:B12 D2:D12");
    assert_eq!(parsed.formula1.as_deref(), Some("(B2>0)"));
    assert_eq!(
        &parsed.formula1_binary.unwrap().rgce[..7],
        &[0x4c, 0, 0, 0, 0, 0, 0xc0]
    );
    assert!(parsed.formula2_binary.is_none());

    let mut malformed = payload;
    malformed[4..8].copy_from_slice(&2u32.to_le_bytes());
    assert!(
        Validation::parse_extension14(&malformed, &Context::default(), crate::raw::Limits::DEFAULT)
            .is_err()
    );
}

#[test]
fn dval_list_payload_preserves_the_formula_override() {
    let mut payload = Vec::new();
    write_xl_wide_string(
        &mut payload,
        "One,\"Two,Three\",Four",
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    assert_eq!(
        crate::data_validation::parse_dval_list(&payload, crate::raw::Limits::DEFAULT).unwrap(),
        "One,\"Two,Three\",Four"
    );
    payload.extend_from_slice(&[0, 0]);
    assert!(
        crate::data_validation::parse_dval_list(&payload, crate::raw::Limits::DEFAULT).is_err()
    );
}

#[test]
fn long_lists_require_and_roundtrip_through_dval_list() {
    let long_list = "x".repeat(256);
    let mut inline = Validation::new(3, "A1".to_string());
    inline.formula1 = Some(long_list.clone());
    assert!(serialize_data_validation(&inline, crate::raw::Limits::DEFAULT).is_err());

    let mut override_rule = Validation::new(3, "A1".to_string());
    override_rule.list_formula = Some(long_list.clone());
    validate_rule(&override_rule).unwrap();
    let payload = serialize_data_validation(&override_rule, crate::raw::Limits::DEFAULT).unwrap();
    let parsed = Validation::parse_classic(
        &payload,
        Some(long_list.clone()),
        &Context::default(),
        crate::raw::Limits::DEFAULT,
    )
    .unwrap();
    assert_eq!(parsed.formula1.as_deref(), Some(long_list.as_str()));
    assert_eq!(parsed.list_formula.as_deref(), Some(long_list.as_str()));
}

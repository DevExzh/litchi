//! Classic and extension icon flags at the BIFF12 boundary.
use litchi_xlsb::Package;
use litchi_xlsb::conditional_formatting::{Icon, IconSet14};
use litchi_xlsb::raw::{Limits, Records, kind};

fn sheet(package: &Package) -> &[u8] {
    package
        .opc_package()
        .get_part(&litchi_opc::PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap()
        .blob()
}

#[test]
fn excel_icons_are_in_order_and_edits_preserve_unused_bits() {
    let original = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb"
    ))
    .unwrap();
    let mut edit = original.edit_conditional_formats().unwrap();
    let mut format = edit.formats(0).unwrap().remove(2);
    assert_eq!(format.ranges, ["D3:D8"]);
    let icons = format.rules[0].icon_set.as_ref().unwrap();
    assert!(icons.show_value && !icons.reverse);
    assert!(
        icons
            .cfvos
            .iter()
            .all(|v| v.save_greater_than_or_equal && v.greater_than_or_equal)
    );
    assert!(!edit.set(0, 2, format.clone()).unwrap());
    let icons = format.rules[0].icon_set.as_mut().unwrap();
    icons.reverse = true;
    icons.show_value = false;
    assert!(edit.set(0, 2, format.clone()).unwrap());
    assert!(!edit.set(0, 2, format).unwrap());
    let (after, patch) = edit.commit().unwrap().into_parts();
    let mut expected = sheet(&original).to_vec();
    let mut records = Records::new(sheet(&original), Limits::DEFAULT);
    let record = records
        .find(|r| r.as_ref().unwrap().kind() == kind::BEGIN_ICON_SET)
        .unwrap()
        .unwrap();
    assert_eq!(record.payload(), [0, 0, 0, 0, 0x78, 0]);
    expected[records.offset() - 2] |= 6;
    assert_eq!(sheet(&after), expected);
    let restored = after.apply_conditional_formats(&patch.inverse()).unwrap();
    assert_eq!(
        restored.into_package().to_bytes().unwrap(),
        original.to_bytes().unwrap()
    );
}

#[test]
fn extension_flags_are_independent() {
    for flags in 0..8_u8 {
        let mut set = IconSet14::new(0, vec![]);
        set.custom_icons = (flags & 1 != 0).then(|| {
            vec![
                Icon {
                    icon_set: 0,
                    index: 0
                };
                3
            ]
        });
        set.show_value = flags & 2 == 0;
        set.reverse = flags & 4 != 0;
        set.unused_flags = 0x58;
        let payload = set.serialize_header(Limits::DEFAULT).unwrap();
        assert_eq!(payload[8..], [flags | 0x58, 0]);
        let header = IconSet14::parse_header(&payload, Limits::DEFAULT).unwrap();
        assert_eq!(header.custom, set.custom_icons.is_some());
        assert_eq!(header.reverse, set.reverse);
        assert_eq!(header.show_value, set.show_value);
        assert_eq!(header.unused_flags, 0x58);
    }
}

#[test]
fn excel_data_bar_and_scale_flags_keep_their_wire_values() {
    use litchi_xlsb::conditional_formatting::write_conditional_formattings;
    let original = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb"
    ))
    .unwrap();
    let worksheet = original.workbook().unwrap().worksheet(0).unwrap();
    let formats = worksheet.conditional_formattings();
    let rules = || formats.iter().flat_map(|group| &group.rules);
    let classic = rules().find_map(|r| r.data_bar.as_ref()).unwrap();
    assert!(classic.show_value);
    let extension = rules().find_map(|r| r.data_bar14.as_ref()).unwrap();
    assert!(extension.show_value && extension.custom_negative_fill);
    assert!(!extension.border && !extension.gradient && !extension.custom_negative_border);
    assert_eq!(rules().filter(|r| r.color_scale.is_some()).count(), 2);
    let headers = |bytes: &[u8]| {
        Records::new(bytes, Limits::DEFAULT)
            .map(Result::unwrap)
            .filter(|r| {
                matches!(
                    r.kind(),
                    kind::BEGIN_DATABAR
                        | kind::BEGIN_DATABAR14
                        | kind::BEGIN_COLOR_SCALE
                        | kind::CFVO
                        | kind::CFVO14
                )
            })
            .map(|r| (r.kind(), r.payload().to_vec()))
            .collect::<Vec<_>>()
    };
    let mut bytes = Vec::new();
    write_conditional_formattings(
        &mut litchi_xlsb::raw::Encoder::new(&mut bytes, Limits::DEFAULT),
        formats,
    )
    .unwrap();
    assert_eq!(headers(&bytes), headers(sheet(&original)));
}

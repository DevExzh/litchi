//! Excel's workbook saved in three formats provides an independent direction oracle.
#![cfg(feature = "sheet")]
use litchi_convert::{Category, FileFormat, Options, Severity, convert};
use litchi_opc::PackURI;
use litchi_xlsb::raw::{Limits, Records, kind};

const XLS: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xls");
const XLSX: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsx");
const XLSB: &[u8] =
    include_bytes!("../../../test-data/microsoft-office/excel/excel-conditional-drawings.xlsb");

fn icons(bytes: &[u8]) -> (Vec<u8>, Vec<Vec<u8>>) {
    let package = litchi_xlsb::Package::from_bytes(bytes).unwrap();
    let part = package
        .opc_package()
        .get_part(&PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap();
    let mut records = Records::new(part.blob(), Limits::DEFAULT).map(Result::unwrap);
    let header = records.find(|r| r.kind() == kind::BEGIN_ICON_SET).unwrap();
    let values = records
        .take_while(|r| r.kind() == kind::CFVO)
        .map(|r| r.payload().to_vec())
        .collect();
    (header.payload().to_vec(), values)
}

fn binary(input: &[u8]) -> Vec<u8> {
    convert(input, FileFormat::Xlsb, &Options::new())
        .unwrap()
        .output
}

#[test]
fn excel_twins_agree_on_the_icon_set_and_threshold_bytes() {
    let (mut header, thresholds) = icons(XLSB);
    assert_eq!(header, [0, 0, 0, 0, 0x78, 0]);
    assert_eq!(thresholds.len(), 3);
    header[4] &= !0x78;
    for input in [XLS, XLSX] {
        let (actual, values) = icons(&binary(input));
        assert_eq!(actual, header);
        assert_eq!(values, thresholds);
    }
}

#[test]
fn reversed_icons_hide_values_and_preserve_strict_thresholds() {
    let mut xml = litchi_xlsx::Package::from_bytes(XLSX)
        .unwrap()
        .into_plain_opc();
    let sheet = xml
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.xml").unwrap())
        .unwrap();
    let raw = std::str::from_utf8(sheet.blob())
        .unwrap()
        .replace(
            "<iconSet iconSet=",
            r#"<iconSet reverse="1" showValue="0" iconSet="#,
        )
        .replace(
            r#"<cfvo type="percent" val="33""#,
            r#"<cfvo gte="0" type="percent" val="33""#,
        );
    sheet.set_blob(raw.into_bytes());
    let xlsx = litchi_xlsx::Package::from_opc(xml)
        .unwrap()
        .to_bytes()
        .unwrap();
    let (header, values) = icons(&binary(&xlsx));
    assert_eq!(header, [0, 0, 0, 0, 6, 0]);
    assert_eq!(&values[1][12..20], &[1, 0, 0, 0, 0, 0, 0, 0]);

    use litchi_xls::sheet_features::{
        Area,
        edit::{Format, FormatRule, Threshold},
    };
    let mut edit = litchi_xls::Package::new()
        .unwrap()
        .edit_sheet_features()
        .unwrap();
    let rule = FormatRule::IconSet {
        set: 0,
        reverse: true,
        show_value: false,
        thresholds: [0., 33., 67.]
            .map(|n| Threshold {
                kind: 4,
                number: Some(n),
                formula: None,
            })
            .to_vec(),
    };
    edit.add_format(
        0,
        &Format {
            ranges: vec![Area::new(2, 3, 7, 3)],
            rule,
            style: Default::default(),
            stop_if_true: false,
        },
    )
    .unwrap();
    let xls = edit.commit().unwrap();
    let converted = binary(xls.patch().after());
    assert_eq!(icons(&converted).0, header);
    // The set, its order, its hidden values and its strict threshold reach
    // XLSX and return to the binary form unchanged.
    let result = convert(&converted, FileFormat::Xlsx, &Options::new()).unwrap();
    let mut findings = result.report.findings_in(Category::ConditionalFormatting);
    assert!(findings.next().is_none());
    assert_eq!(icons(&binary(&result.output)), icons(&converted));
    // The XLS writer has no visual rules yet, and says so.
    let result = convert(&converted, FileFormat::Xls, &Options::new()).unwrap();
    let mut findings = result.report.findings_in(Category::ConditionalFormatting);
    assert_eq!(findings.next().unwrap().severity, Severity::Dropped);
}

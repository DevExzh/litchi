use super::{binary, book, cached};
use litchi_ops::{Key, props};

#[test]
fn a_hidden_row_reaches_subtotals_through_nested_names() {
    let f = binary(&book(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>SUBTOTAL(109,Sales)</f><v>4</v></c>
        <c r="C1"><f>SUBTOTAL(103,ViaSales)</f><v>2</v></c><c r="D1"><f>SUM(Sales)</f><v>4</v></c>
        <c r="E1"><f>B1+1</f><v>5</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>"#,
        "",
        r#"<definedName name="Sales">Sheet1!$A$1:$A$9</definedName><definedName name="ViaSales">Sales</definedName>"#,
    ));
    for (row, keep) in [(10, true), (3, false)] {
        let out = f
            .set(
                format!("/Sheet1/row[{row}]").as_str(),
                props! {Key::wire("hidden")=>true},
            )
            .unwrap();
        for col in ["B", "C", "E"] {
            assert_eq!(
                cached(&out, &format!("/Sheet1/{col}1")).is_some(),
                keep,
                "{col}{row}"
            );
        }
        assert!(cached(&out, "/Sheet1/D1").is_some());
    }
}

#[test]
fn aggregate_sees_visibility_through_a_name() {
    use litchi_opc::{OpcPackage, PackURI};
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    // Conversion cannot author AGGREGATE. Bind the XLFN call directly.
    let f = binary(&book(
        r#"<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>AggregateTotals</f><v>2</v></c></row>"#,
        "",
        r#"<definedName name="AggregateTotals">Sheet1!$A$1</definedName><definedName name="Sales">Sheet1!$A$1:$A$2</definedName>"#,
    ));
    let mut opc = OpcPackage::from_bytes(&f.to_bytes().unwrap(), Default::default()).unwrap();
    let wb = opc
        .get_part_mut(&PackURI::new("/xl/workbook.bin").unwrap())
        .unwrap();
    let utf16 = |s: &str| {
        s.encode_utf16()
            .flat_map(u16::to_le_bytes)
            .collect::<Vec<_>>()
    };
    let mut bytes = wb.blob().to_vec();
    let old = utf16("AggregateTotals");
    let at = bytes.windows(old.len()).position(|v| v == old).unwrap();
    bytes[at..at + old.len()].copy_from_slice(&utf16("_xlfn.AGGREGATE"));
    wb.set_blob(bytes);
    let uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    let ws = opc.get_part_mut(&uri).unwrap();
    let mut data = Vec::new();
    let mut out = Encoder::new(&mut data, Limits::DEFAULT);
    for r in Records::new(ws.blob(), Limits::DEFAULT) {
        let r = r.unwrap();
        let mut p = r.payload().to_vec();
        if r.kind() == kind::FMLA_NUM {
            // Append the two integers, the second name and a four-operand call.
            p[18..22].copy_from_slice(&20u32.to_le_bytes());
            p.splice(
                27..27,
                [0x1e, 9, 0, 0x1e, 5, 0, 0x23, 2, 0, 0, 0, 0x42, 4, 0xff, 0],
            );
        }
        out.write_record(r.kind(), &p).unwrap();
    }
    ws.set_blob(data);
    let mut bytes = Vec::new();
    opc.write_to(&mut bytes).unwrap();
    let file = litchi_ops::open_bytes(bytes).unwrap();
    for (row, keep) in [(3, true), (1, false)] {
        let changed = file
            .set(
                format!("/Sheet1/row[{row}]").as_str(),
                props! {Key::wire("hidden")=>true},
            )
            .unwrap();
        let pkg = OpcPackage::from_bytes(&changed.to_bytes().unwrap(), Default::default()).unwrap();
        assert_eq!(
            Records::new(pkg.get_part(&uri).unwrap().blob(), Limits::DEFAULT)
                .any(|r| r.unwrap().kind() == kind::FMLA_NUM),
            keep
        );
    }
}

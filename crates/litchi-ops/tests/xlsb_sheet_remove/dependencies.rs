//! Binary references from surviving sheets and connection parameters.

use super::{
    BatchMode, Code, FIRST, FileFormat, SECOND, check_batch, create, open_owner, part, remove_batch,
};
use litchi_opc::{OpcPackage, PackURI};
use litchi_xlsb::raw::{Encoder, Records, kind};

fn remove(bytes: &[u8], path: &'static str) -> Vec<u8> {
    let source = open_owner(bytes, false);
    let saved = source.remove(path).unwrap().to_bytes().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        check_batch(&source, remove_batch(path), mode, &saved);
        let reopened = open_owner(&saved, true);
        create(FileFormat::Xlsb)
            .unwrap()
            .batch(reopened.dump().unwrap().items(), mode)
            .unwrap();
    }
    saved
}

#[test]
fn deleting_a_table_sheet_breaks_only_its_structured_references() {
    let data = include_bytes!("../../../../test-data/ooxml/xlsb/line-edit-formulas.xlsb");
    let saved = remove(data, SECOND);
    let result = open_owner(&saved, true);
    for (cell, expected) in [
        ("B177", "SUM(#REF!)"),
        ("B188", r#"SUMIF(#REF!,">15",#REF!)"#),
    ] {
        let path = format!("/Calc/{cell}");
        let node = result.get(&path).unwrap();
        let view = node.view();
        let prop = |key: &str| {
            view.format()
                .unwrap()
                .find(|p| p.key() == key)
                .map(|p| p.value().to_string())
        };
        assert_eq!(prop("formula").as_deref(), Some(expected));
        assert_eq!(prop("cachedValue"), None);
    }
    // Excel sets fInvalid and uses the deleted table ID, preserving
    // the XTI, selectors and column ordinals. B188 has two operands.
    let operands = |bytes: &[u8]| {
        bytes
            .windows(14)
            .filter(|w| w[..4] == [0x18, 0x19, 1, 0])
            .map(<[u8]>::to_vec)
            .collect::<Vec<_>>()
    };
    let mut expected = operands(&part(data, "/xl/worksheets/sheet4.bin"));
    assert_eq!(expected.len(), 6);
    for token in &mut expected {
        token[5] |= 0x10;
        token[6..10].fill(0xff);
    }
    assert_eq!(
        operands(&part(&saved, "/xl/worksheets/sheet4.bin")),
        expected
    );
    let workbook = part(&saved, "/xl/workbook.bin");
    assert!(
        workbook
            .windows(10)
            .any(|w| w == [0x18, 0x19, 1, 0, 1, 0x10, 255, 255, 255, 255])
    );
}

const CONNECTIONS: &str = "/xl/connections.bin";

fn with_parameter(xti: u8) -> Vec<u8> {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-connections.xlsb");
    let mut opc = OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let uri = PackURI::new(CONNECTIONS).unwrap();
    let mut data = Vec::new();
    let mut writer = Encoder::new(&mut data, Default::default());
    for item in Records::new(opc.get_part(&uri).unwrap().blob(), Default::default()) {
        let r = item.unwrap();
        writer.write_record(r.kind(), r.payload()).unwrap();
        if r.kind() == kind::END_EC_DB_PROPS {
            // Excel's auto-refresh cell parameter, bound to $B$5.
            writer
                .write_record(kind::BEGIN_EC_PARAMS, &1u32.to_le_bytes())
                .unwrap();
            let mut payload = vec![10, 0, 12, 0, 0, 0, 0, 0];
            Encoder::new(&mut payload, Default::default())
                .write_wide_string("Param")
                .unwrap();
            payload.extend([9, 0, 0, 0, 0x3a, xti, 0, 4, 0, 0, 0, 1, 0, 0, 0, 0, 0]);
            writer.write_record(kind::BEGIN_EC_PARAM, &payload).unwrap();
            writer.write_record(kind::END_EC_PARAM, &[]).unwrap();
            writer.write_record(kind::END_EC_PARAMS, &[]).unwrap();
        }
    }
    opc.replace_part_payloads(vec![(uri, data)]).unwrap();
    let mut out = Vec::new();
    opc.write_to(&mut out).unwrap();
    out
}

#[test]
fn parameter_keeps_its_link_when_the_target_moves_or_is_deleted() {
    let bytes = with_parameter(1);
    let file = open_owner(&bytes, false);
    let err = file.remove(FIRST).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.message().contains("Power Query"));
    assert_eq!(file.to_bytes().unwrap(), bytes);
    let extra = file
        .add(
            "/",
            super::NewNode::wire("sheet").at(litchi_ops::Placement::Start),
        )
        .unwrap()
        .file
        .to_bytes()
        .unwrap();
    for (source, path, tab) in [(&extra, FIRST, 1i32), (&bytes, SECOND, -1)] {
        let saved = remove(source, path);
        let param = |data: &[u8]| {
            Records::new(data, Default::default())
                .map(Result::unwrap)
                .find(|r| r.kind() == kind::BEGIN_EC_PARAM)
                .unwrap()
                .payload()
                .to_vec()
        };
        assert_eq!(
            param(&part(&saved, CONNECTIONS)),
            param(&part(&bytes, CONNECTIONS))
        );
        let workbook = part(&saved, "/xl/workbook.bin");
        let links = Records::new(&workbook, Default::default())
            .map(Result::unwrap)
            .find(|r| r.kind() == kind::EXTERN_SHEET)
            .unwrap();
        assert_eq!(&links.payload()[20..24], &tab.to_le_bytes());
        assert_eq!(&links.payload()[24..28], &tab.to_le_bytes());
    }
    let bytes = with_parameter(99);
    let file = open_owner(&bytes, false);
    let err = file.remove(SECOND).unwrap_err();
    assert_eq!(err.code(), Code::UnsupportedCapability);
    assert!(err.message().contains("connection parameter"));
    assert_eq!(file.to_bytes().unwrap(), bytes);
}

#[test]
fn a_deleted_parameter_target_does_not_block_another_removal() {
    let source = open_owner(&with_parameter(1), false)
        .add(
            "/",
            super::NewNode::wire("sheet").at(litchi_ops::Placement::Start),
        )
        .unwrap()
        .file;
    let broken = source.remove("/Sheet1").unwrap().to_bytes().unwrap();
    let saved = remove(&broken, FIRST);
    assert_eq!(part(&saved, CONNECTIONS), part(&broken, CONNECTIONS));
    let workbook = part(&saved, "/xl/workbook.bin");
    let xti = Records::new(&workbook, Default::default())
        .map(Result::unwrap)
        .find(|r| r.kind() == kind::EXTERN_SHEET)
        .unwrap();
    assert_eq!(&xti.payload()[20..28], &[0xff; 8]);
}

#[test]
fn parameter_refusals_identify_the_connection_and_parameter() {
    for (link, path) in [(99, SECOND), (1, FIRST)] {
        let file = open_owner(&with_parameter(link), false);
        let error = file.remove(path).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedCapability);
        for name in ["Query - native-query-010", "Param"] {
            assert!(error.message().contains(name), "{error}");
        }
        assert!(!error.message().contains("Provider="));
    }
}

#[test]
fn excel_formula_groups_survive_deletion_of_a_peer_or_their_input_sheet() {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xlsb");
    let same = remove(bytes, SECOND);
    let tab = "/xl/worksheets/sheet1.bin";
    // The view selects the remaining sheet. Its cell records stay intact.
    let cells = |bytes: &[u8]| {
        let data = part(bytes, tab);
        let at = Records::new(&data, Default::default())
            .map(Result::unwrap)
            .find(|r| r.kind() == kind::BEGIN_SHEET_DATA)
            .unwrap()
            .offset();
        data[at..].to_vec()
    };
    assert_eq!(cells(&same), cells(bytes));
    let lost = remove(bytes, FIRST);
    // FILTER is opaque in the CLI. Its sheet references use slot zero,
    // which Excel marks deleted without altering the member pointers.
    let package = litchi_xlsb::Package::from_bytes(&lost).unwrap();
    let book = package.workbook().unwrap();
    let sheet = book.worksheet(0).unwrap();
    let workbook = part(&lost, "/xl/workbook.bin");
    let links = Records::new(&workbook, Default::default())
        .map(Result::unwrap)
        .find(|r| r.kind() == kind::EXTERN_SHEET)
        .unwrap();
    assert_eq!(&links.payload()[8..16], &[0xff; 8]);
    for row in 3..=4 {
        for col in 3..=4 {
            let cell = sheet.get_cell(row, col).unwrap();
            assert_eq!(cell.formula_range().as_deref(), Some("D4:E5"));
            assert_eq!(cell.formula_flags().unwrap() & 2, 2);
        }
    }
}

#[test]
fn direct_parameter_tracks_its_cell_and_retains_a_deleted_address() {
    let mut bytes = with_parameter(1);
    // Include Excel's optional refresh and field records on a standalone
    // query. These carry field IDs, not the output range.
    let mut opc = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let uri = PackURI::new("/xl/queryTables/queryTable2.bin").unwrap();
    let output = opc.get_part_mut(&uri).unwrap();
    let mut data = output.blob().to_vec();
    let end = Records::new(&data, Default::default())
        .last()
        .unwrap()
        .unwrap()
        .offset();
    let mut refresh = Vec::new();
    let mut writer = Encoder::new(&mut refresh, Default::default());
    for (k, p) in [
        (0x1c1, &[16, 0, 1, 0, 0, 0, 0, 0, 0, 0][..]),
        (0x1c7, &[0; 4]),
        (0x1c8, &[]),
        (0x1c2, &[]),
    ] {
        writer
            .write_record(litchi_xlsb::raw::Kind::new(k).unwrap(), p)
            .unwrap();
    }
    data.splice(end..end, refresh);
    output.set_blob(data);
    bytes = litchi_opc::PackageWriter::to_bytes(&opc).unwrap();
    let source = open_owner(&bytes, false);
    let original = part(&bytes, CONNECTIONS);
    let formula = original
        .windows(17)
        .position(|p| p.starts_with(&[9, 0, 0, 0, 0x3a, 1, 0, 4]))
        .unwrap();
    for (path, row, col, token) in [
        ("/Sheet1/row[2]", 3, 1, 0x3a),
        ("/Sheet1/col[A]", 4, 0, 0x3a),
        ("/Sheet1/row[5]", 4, 1, 0x3c),
        ("/Sheet1/col[B]", 4, 1, 0x3c),
    ] {
        let mut expected = original.clone();
        expected[formula + 4] = token;
        expected[formula + 7] = row;
        expected[formula + 11] = col;
        let saved = remove(&bytes, path);
        assert_eq!(part(&saved, CONNECTIONS), expected);
        if token == 0x3c {
            let again = open_owner(&saved, false).remove("/Sheet1/row[1]").unwrap();
            assert_eq!(part(&again.to_bytes().unwrap(), CONNECTIONS), expected);
        }
    }
    // A relative address keeps its flags while its coordinates shift.
    let mut opc = OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let mut relative = original.clone();
    relative[formula + 12] = 0xc0;
    opc.replace_part_payloads(vec![(PackURI::new(CONNECTIONS).unwrap(), relative.clone())])
        .unwrap();
    let data = litchi_opc::PackageWriter::to_bytes(&opc).unwrap();
    for (path, row, col) in [("/Sheet1/row[2]", 3, 1), ("/Sheet1/col[A]", 4, 0)] {
        let mut expected = relative.clone();
        expected[formula + 7] = row;
        expected[formula + 11] = col;
        assert_eq!(part(&remove(&data, path), CONNECTIONS), expected);
    }
    let mut insert = super::BatchItem::new("add");
    insert.parent = Some("/Sheet1".into());
    insert.index = Some(0);
    insert.kind = Some("row".into());
    let mut column = insert.clone();
    column.kind = Some("column".into());
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = source
            .batch([insert.clone(), column.clone()], mode)
            .unwrap();
        let mut expected = original.clone();
        expected[formula + 7] = 5;
        expected[formula + 11] = 2;
        assert_eq!(
            part(&result.file().to_bytes().unwrap(), CONNECTIONS),
            expected
        );
        let undo = result.patch().inverse().apply(result.file()).unwrap();
        assert_eq!(undo.to_bytes().unwrap(), bytes);
    }
}

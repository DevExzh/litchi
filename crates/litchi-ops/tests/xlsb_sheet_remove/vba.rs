//! Sheet operations on Excel projects with and without document modules.

use super::{
    BatchItem, BatchMode, Code, FIRST, File, FileFormat, NewNode, Props, SECOND, check_batch,
    create, open_owner, part, remove_batch, sheet_names,
};
use litchi_ops::{Key, Placement};

const MACRO: &[u8] =
    include_bytes!("../../../../test-data/microsoft-office/excel/excel-recorded-macro.xlsb");
const BOUND: &[u8] =
    include_bytes!("../../../../test-data/poi/test-data/spreadsheet/testVarious.xlsb");

fn added(file: &File) -> File {
    file.add(
        "/",
        NewNode::wire("sheet")
            .at(Placement::Start)
            .prop(Key::wire("name"), "Blank"),
    )
    .unwrap()
    .file
}

#[test]
fn only_worksheets_with_document_modules_need_excel_for_deletion() {
    const PROJECT: &str = "/xl/vbaProject.bin";
    for bytes in [MACRO, BOUND] {
        let original = part(bytes, PROJECT);
        for eager in [false, true] {
            let source = open_owner(bytes, eager);
            let inserted = added(&source);
            let saved = inserted.to_bytes().unwrap();
            let dump = inserted.dump().unwrap();
            assert_eq!(
                dump.warnings()
                    .iter()
                    .filter(|error| error.message().contains("VBA project"))
                    .count(),
                1
            );
            assert_eq!(part(&saved, PROJECT), original);
            assert_eq!(sheet_names(&inserted)[0], "Blank");
            let mut add = BatchItem::new("add");
            add.parent = Some("/".into());
            add.kind = Some("sheet".into());
            add.index = Some(0);
            add.props = Some(Props::from_wire([("name", "Blank")]));
            let reopened = open_owner(&saved, eager);
            let kept = reopened.remove(FIRST).unwrap().to_bytes().unwrap();
            assert_eq!(part(&kept, PROJECT), original);
            assert_eq!(sheet_names(&open_owner(&kept, eager)), sheet_names(&source));
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                check_batch(&source, add.clone(), mode, &saved);
                check_batch(&reopened, remove_batch(FIRST), mode, &kept);
                create(FileFormat::Xlsb)
                    .unwrap()
                    .batch(dump.items(), mode)
                    .unwrap();
            }
            if bytes == BOUND {
                let printer = "/xl/printerSettings/printerSettings1.bin";
                assert_eq!(part(&kept, printer), part(bytes, printer));
                let moved = reopened.move_to(SECOND, Placement::Start).unwrap();
                let renamed = moved
                    .set(FIRST, Props::from_wire([("name", "Renamed")]))
                    .unwrap();
                let after = renamed.to_bytes().unwrap();
                assert_eq!(part(&after, PROJECT), original);
                let sheet = "/xl/worksheets/sheet1.bin";
                assert_eq!(part(&after, sheet), part(bytes, sheet));
                let error = renamed.remove(FIRST).unwrap_err();
                assert_eq!(error.code(), Code::UnsupportedCapability);
                assert!(error.message().contains("VBA code name"), "{error}");
                assert_eq!(renamed.to_bytes().unwrap(), after);
                renamed.remove(SECOND).unwrap();
            } else {
                let stripped = reopened.remove(SECOND).unwrap();
                assert_eq!(sheet_names(&stripped), ["Blank"]);
                assert_eq!(part(&stripped.to_bytes().unwrap(), PROJECT), original);
            }
        }
    }
}

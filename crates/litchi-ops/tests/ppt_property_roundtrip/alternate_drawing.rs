use super::{File, TEXT, open, same, set};

#[test]
fn table_frames_keep_the_grid_and_cell_text_updates_both_copies() {
    use litchi_ppt::odraw::{Kind, RecordKind};
    let source = open(TEXT);
    let table = "/slide[3]/table[1]";
    let cell = "/slide[3]/table[1]/tr[1]/tc[1]";
    let placeholder = "/slide[2]/shape[2]";
    let records = |file: &File| {
        let bytes = file.to_bytes().unwrap();
        let package = litchi_ppt::Package::from_bytes(&bytes).unwrap();
        let reader = package.presentation().unwrap();
        let mut records = Vec::new();
        for n in [1, 2] {
            let slide = reader.slide_at(n).unwrap().unwrap();
            let drawing = slide.officeart_drawing().unwrap().unwrap();
            let shape = drawing
                .shapes()
                .iter()
                .find(|s| {
                    if n == 1 {
                        s.id() == 5122
                    } else {
                        s.kind() == Kind::Table
                    }
                })
                .unwrap();
            for owner in std::iter::once(shape).chain(shape.children()) {
                let opt = owner.meta().find(RecordKind::TertiaryOpt).unwrap();
                records.push(opt.map(|r| r.data().to_vec()).unwrap_or_default());
            }
        }
        records
    };
    let before = records(&source);
    assert!(
        before
            .iter()
            .all(|data| data.windows(4).any(|v| v == b"PK\x03\x04"))
    );
    // Keep the original table flags, row array descriptor and complex bytes.
    let rows = usize::try_from(u32::from_le_bytes(before[1][8..12].try_into().unwrap())).unwrap();
    let table_props = [&before[1][..12], &before[1][18..18 + rows]].concat();
    same(&source, table, &["name=Content Placeholder 3", "x=66pt"]);
    same(&source, cell, &["text=Item"]);
    for (path, edit) in [
        (table, "alt=Sales"),
        (table, "name=Sales"),
        (table, "width=5in"),
        (table, "x=1in"),
        (cell, "fill=FF0000"),
        (cell, "text=Fruit"),
        (cell, "italic=true"),
        (placeholder, "name=List"),
        (placeholder, "text=Fruit"),
    ] {
        let file = set(&source, path, &[edit]);
        let actual = records(&file);
        let mut expected = before.clone();
        if path == placeholder {
            expected[0].clear();
        } else if path == cell {
            expected[2].clear();
            if edit == "text=Fruit" {
                // Edits of the frame leave the grid alone. A text edit
                // replaces its XML cell while keeping native row sizes.
                let data = &actual[1];
                assert_eq!(&data[..14], &before[1][..14]);
                assert_eq!(&data[18..18 + rows], &before[1][18..18 + rows]);
                let blob = &data[18 + rows..];
                assert_eq!(
                    u32::from_le_bytes(data[14..18].try_into().unwrap()) as usize,
                    blob.len()
                );
                let reader = litchi_opc::phys_pkg::PhysPkgReader::new(
                    blob,
                    litchi_opc::SourceLimits::default(),
                )
                .unwrap();
                let frame =
                    String::from_utf8(reader.read_member("drs/e2oDoc.xml").unwrap()).unwrap();
                assert!(frame.contains("<a:t>Fruit</a:t>"));
                assert!(!frame.contains("<a:t>Item</a:t>"));
                assert!(frame.contains("<a:t>Quantity</a:t>"));
                expected[1].clone_from(data);
            } else {
                expected[1].clone_from(&table_props);
            }
        }
        assert!(actual == expected, "{path} {edit}");
        same(&file, path, &[edit]);
    }
}

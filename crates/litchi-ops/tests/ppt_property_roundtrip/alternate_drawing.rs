use super::{File, TEXT, open, same, set};

#[test]
fn edits_discard_only_the_changed_shapes_alternate_drawingml() {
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
        let mut expected = before.clone();
        if path == placeholder {
            expected[0].clear();
        } else {
            expected[1].clone_from(&table_props);
            if path == cell {
                expected[2].clear();
            }
        }
        let file = set(&source, path, &[edit]);
        assert!(records(&file) == expected, "{path} {edit}");
        same(&file, path, &[edit]);
    }
}

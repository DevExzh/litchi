use super::{File, TEXT, open, same, set};

#[test]
fn table_frames_keep_the_grid_and_visible_cell_edits_use_native_formatting() {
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
        } else if path == cell || edit == "width=5in" {
            if path == cell {
                expected[2].clear();
            }
            // Visible cells keep their formatted native content. PowerPoint
            // must not prefer a cached unformatted copy of the table.
            expected[1].clone_from(&table_props);
        }
        assert!(actual == expected, "{path} {edit}");
        same(&file, path, &[edit]);
    }
}

const GRIDS: &str = "ole/ppt/powerpoint-grids.ppt";

fn properties(file: &File, slide_no: usize, child: Option<usize>) -> Vec<u8> {
    use litchi_ppt::odraw::{Kind, RecordKind};
    let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let reader = package.presentation().unwrap();
    let slide = reader.slide_at(slide_no - 1).unwrap().unwrap();
    let drawing = slide.officeart_drawing().unwrap().unwrap();
    let group = drawing
        .shapes()
        .iter()
        .find(|s| s.kind() == Kind::Table)
        .unwrap();
    let shape = child.map_or(group, |i| &group.children()[i]);
    shape
        .meta()
        .find(RecordKind::TertiaryOpt)
        .unwrap()
        .map(|r| r.data().to_vec())
        .unwrap_or_default()
}

fn frame(file: &File, slide_no: usize) -> Option<String> {
    let data = properties(file, slide_no, None);
    let at = data.windows(4).position(|w| w == b"PK\x03\x04")?;
    let reader =
        litchi_opc::phys_pkg::PhysPkgReader::new(&data[at..], litchi_opc::SourceLimits::default())
            .unwrap();
    Some(String::from_utf8(reader.read_member("drs/e2oDoc.xml").unwrap()).unwrap())
}

fn cell(xml: &str, row: usize, col: usize) -> &str {
    let row = xml.split("<a:tr ").nth(row).unwrap();
    row.split("</a:tc>").nth(col - 1).unwrap()
}

#[test]
fn visible_text_uses_native_runs_for_cell_and_row_sets() {
    for (slide, suffix, key) in [
        (1, "tr[1]/tc[1]", "text"),
        (1, "tr[3]", "c2"),
        (5, "tr[1]/tc[1]", "text"),
    ] {
        let file = open(GRIDS);
        let path = format!("/slide[{slide}]/table[1]/{suffix}");
        let updated = set(&file, &path, &[&format!("{key}=NEW1")]);
        assert!(frame(&updated, slide).is_none(), "{path}");
        let target = if key == "c2" {
            format!("{path}/tc[2]")
        } else {
            path
        };
        let before = super::props(&file, &target);
        let after = super::props(&updated, &target);
        if slide == 5 {
            // The two original paragraphs have different alignment. A
            // single replacement takes the first paragraph's right alignment.
            assert_eq!(after["align"], "right");
            continue;
        }
        for p in ["align", "color", "size", "bold", "italic"] {
            assert_eq!(before.get(p), after.get(p), "{target} {p}");
        }
    }
}
#[test]
fn populated_merge_discards_stale_child_copy() {
    let file = open(GRIDS);
    for (slide, r, c, h, w, index) in [(1, 1, 2, 3, 2, 1), (3, 2, 2, 2, 2, 2)] {
        let path = format!("/slide[{slide}]/table[1]/tr[{r}]/tc[{c}]");
        let next = set(
            &file,
            &path,
            &[&format!("rowspan={h}"), &format!("colspan={w}")],
        );
        assert!(!properties(&file, slide, Some(index)).is_empty());
        assert!(properties(&next, slide, Some(index)).is_empty(), "{path}");
        let xml = frame(&next, slide).unwrap();
        assert!(cell(&xml, r, c).contains("r3c3"));
    }
}
#[test]
fn rounded_hidden_column_is_addressable_and_protected() {
    let file = open(GRIDS);
    let table = "/slide[6]/table[1]";
    assert_eq!(super::props(&file, table)["columns"], "4");
    let next = set(&file, "/slide[6]/table[1]/col[4]", &["width=120pt"]);
    assert_eq!(super::props(&next, table)["columns"], "4");
    assert!(
        next.set(
            "/slide[6]/table[1]/tr[1]/tc[1]",
            super::wire_entries(["fill=FF0000"])
        )
        .is_err()
    );
}
#[test]
fn inserted_bands_inherit_character_and_paragraph_properties() {
    use litchi_ops::{Key, NewNode, Placement};
    let file = open(GRIDS);
    for (kind, key, r, c) in [("tr", "c2", 2, 2), ("col", "text", 2, 2)] {
        let node = NewNode::wire(kind)
            .at(Placement::Position(litchi_core::Position::new(1)))
            .prop(Key::wire(key), "Seed");
        let next = file.add("/slide[1]/table[1]", node).unwrap().file;
        let xml = frame(&next, 1).unwrap();
        let tc = cell(&xml, r, c);
        assert!(
            tc.contains("Seed") && tc.contains("7030A0") && tc.contains("sz=\"1800\""),
            "{tc}"
        );
    }
    let next = file
        .add(
            "/slide[5]/table[1]",
            NewNode::wire("tr").at(Placement::Start),
        )
        .unwrap()
        .file;
    let xml = frame(&next, 5).unwrap();
    let link = cell(&xml, 1, 2);
    assert!(
        link.contains("algn=\"ctr\"") && !link.contains("a:hlink"),
        "{link}"
    );
}
#[test]
fn split_pieces_take_the_anchor_fill_and_character_format() {
    let file = open(GRIDS);
    for (slide, r, c) in [(2, 2, 2), (4, 1, 1)] {
        let path = format!("/slide[{slide}]/table[1]/tr[{r}]/tc[{c}]");
        let next = set(&file, &path, &["rowspan=1", "colspan=1"]);
        let xml = frame(&next, slide).unwrap();
        for (i, j) in [(r, c + 1), (r + 1, c), (r + 1, c + 1)] {
            let tc = cell(&xml, i, j);
            assert!(tc.contains("FFE699"), "{tc}");
            assert!(
                tc.contains("a:endParaRPr")
                    && tc.contains(if slide == 2 { "7030A0" } else { "C00000" }),
                "{tc}"
            );
        }
    }
}
#[test]
fn deleting_a_column_preserves_remaining_widths() {
    let file = open(GRIDS);
    let path = "/slide[1]/table[1]";
    let next = file.remove(&format!("{path}/col[2]")).unwrap();
    for (i, j) in [(1, 1), (3, 2), (4, 3)] {
        assert_eq!(
            super::props(&file, &format!("{path}/col[{i}]"))["width"],
            super::props(&next, &format!("{path}/col[{j}]"))["width"]
        );
    }
}

#[test]
fn deletion_reveals_the_continuation_fill() {
    let file = open(GRIDS);
    for kind in ["tr", "col"] {
        let old = frame(&file, 2).unwrap();
        let original = if kind == "tr" {
            cell(&old, 3, 2)
        } else {
            cell(&old, 2, 3)
        };
        let next = file
            .remove(&format!("/slide[2]/table[1]/{kind}[2]"))
            .unwrap();
        let xml = frame(&next, 2).unwrap();
        assert_eq!(
            cell(&xml, 2, 2).split_once("<a:tcPr>").unwrap().1,
            original.split_once("<a:tcPr>").unwrap().1
        );
    }
}
#[test]
fn table_resize_keeps_margins_and_hidden_boundaries() {
    let file = open(GRIDS);
    for (key, dim) in [("width", "cx"), ("height", "cy")] {
        let change = format!("{key}=300pt");
        let hidden = set(&file, "/slide[4]/table[1]", &[&change]);
        let xml = frame(&hidden, 4).unwrap();
        assert!(xml.contains(&format!("{dim}=\"3810000\"")), "{key}");
        let visible = set(&file, "/slide[1]/table[1]", &[&change]);
        assert!(frame(&visible, 1).is_none(), "{key}");
    }
}
#[test]
fn covered_cell_refusal_names_the_anchor() {
    let file = open(GRIDS);
    for key in ["text=New", "bold=true", "fill=FF0000", "colspan=2"] {
        let error = file
            .set("/slide[2]/table[1]/tr[3]/tc[3]", super::wire_entries([key]))
            .unwrap_err();
        assert!(error.message().contains("tr[2]/tc[2]"), "{error}");
    }
}
#[test]
fn merge_and_link_refusals_identify_the_obstacle() {
    let file = open(GRIDS);
    let e = file
        .set(
            "/slide[2]/table[1]/tr[2]/tc[1]",
            super::wire_entries(["colspan=2"]),
        )
        .unwrap_err();
    assert!(e.message().contains("merged cell"), "{e}");
    let e = file.remove("/slide[5]/table[1]/tr[1]").unwrap_err();
    assert!(e.message().contains("link"), "{e}");
}

#[test]
fn timing_refusal_explains_the_blocked_structural_edit() {
    let file = open("poi/test-data/slideshow/42520.ppt");
    let err = file.remove("/slide[14]/table[1]/tr[1]").unwrap_err();
    assert!(err.message().contains("timing"), "{err}");
}

#[test]
fn ungrouping_a_scaled_table_uses_its_new_frame() {
    let file = open("ole/ppt/scaled-tables.ppt");
    let visible = set(&file, "/slide[1]/group[1]", &["ungroup=true"]);
    assert!(frame(&visible, 1).is_none());
    let hidden = set(&file, "/slide[6]/group[1]", &["ungroup=true"]);
    let grid = frame(&hidden, 6).unwrap();
    assert!(grid.contains("cx=\"3810000\""));
    assert_eq!(grid.matches("<a:gridCol ").count(), 4);
}

#[test]
fn resizing_a_grouped_table_updates_its_alternate_frame() {
    let file = open("ole/ppt/scaled-tables.ppt");
    let size = ["width=450pt", "height=220pt"];
    let release = |slide: usize| {
        let group = format!("/slide[{slide}]/group[1]");
        let sized = set(&file, &format!("{group}/table[1]"), &size);
        set(&sized, &group, &["ungroup=true"])
    };
    assert!(frame(&release(1), 1).is_none());
    let grid = frame(&release(6), 6).unwrap();
    assert!(grid.contains("cx=\"5715000\""), "{grid}");
    assert_eq!(grid.matches("<a:gridCol ").count(), 4);
}

#[test]
fn joining_populated_cells_lets_powerpoint_grow_the_row() {
    let path = "/slide[1]/table[1]/tr[2]/tc[1]";
    let next = set(&open(GRIDS), path, &["colspan=4"]);
    assert_eq!(super::text(&next, path), "r2c1\rr2c2\rr2c3\rr2c4");
    assert!(frame(&next, 1).is_none());
}

#[test]
fn shrinking_table_bands_leaves_room_for_native_text() {
    let file = open(GRIDS);
    for (child, edit) in [
        ("/col[2]", "width=30pt"),
        ("/tr[2]", "height=12pt"),
        ("", "colWidths=120pt,30pt,80pt,140pt"),
        ("", "rowHeight=12pt"),
    ] {
        let path = format!("/slide[1]/table[1]{child}");
        let next = set(&file, &path, &[edit]);
        assert!(frame(&next, 1).is_none(), "{edit}");
        same(&next, &path, &[edit]);
    }
}

#[test]
fn equal_band_sizes_keep_the_powerpoint_frame() {
    let file = open(GRIDS);
    for (child, key) in [("tr", "height"), ("col", "width")] {
        let path = format!("/slide[1]/table[1]/{child}[2]");
        let value = &super::props(&file, &path)[key];
        same(&file, &path, &[&format!("{key}={value}")]);
    }
}

#[test]
fn multiline_seeds_let_powerpoint_grow_rows_on_either_axis() {
    use litchi_ops::{Key, NewNode, Placement};
    let file = open(GRIDS);
    for (kind, key, text) in [
        ("tr", "c3", "one\ntwo\nthree\nfour"),
        ("col", "text", "one\rtwo\rthree\rfour"),
    ] {
        let node = NewNode::wire(kind)
            .at(Placement::Position(litchi_core::Position::new(1)))
            .prop(Key::wire(key), text);
        let next = file.add("/slide[1]/table[1]", node).unwrap().file;
        let column = if kind == "tr" { 3 } else { 2 };
        let path = format!("/slide[1]/table[1]/tr[2]/tc[{column}]");
        assert_eq!(super::text(&next, &path), "one\rtwo\rthree\rfour");
        assert!(frame(&next, 1).is_none(), "{kind}");
    }
}

#[test]
fn column_commands_accept_multiline_seeds_in_both_batch_modes() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let file = open(GRIDS);
    for kind in ["col", "column"] {
        let mut item = BatchItem::new("add");
        item.parent = Some("/slide[1]/table[1]".into());
        item.kind = Some(kind.into());
        item.index = Some(1);
        item.props = Some(Props::from_wire([("text", "a\r\nb\nc\rd")]));
        let single = file.apply(&item).unwrap();
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let batch = file.batch([&item], mode).unwrap();
            let next = batch.file();
            assert!(next.to_bytes().unwrap() == single.file().to_bytes().unwrap());
            for row in 1..=3 {
                let path = format!("/slide[1]/table[1]/tr[{row}]/tc[2]");
                assert_eq!(super::text(next, &path), "a\rb\rc\rd");
            }
            assert!(
                batch
                    .patch()
                    .inverse()
                    .apply(next)
                    .unwrap()
                    .to_bytes()
                    .unwrap()
                    == file.to_bytes().unwrap()
            );
        }
    }
}

#[test]
fn multiline_insert_keeps_the_only_copy_of_a_hidden_column() {
    use litchi_ops::{Key, NewNode, Placement};
    let row = NewNode::wire("tr")
        .at(Placement::Start)
        .prop(Key::wire("c1"), "one\ntwo");
    let file = open(GRIDS).add("/slide[4]/table[1]", row).unwrap().file;
    let xml = frame(&file, 4).unwrap();
    assert_eq!(xml.matches("<a:gridCol ").count(), 2);
    assert_eq!(
        super::text(&file, "/slide[4]/table[1]/tr[1]/tc[1]"),
        "one\rtwo"
    );
}

#[test]
fn scaled_groups_keep_the_table_editable_before_and_after_ungrouping() {
    use litchi_ops::{BatchItem, BatchMode, Props};
    let source = open("ole/ppt/scaled-tables.ppt");
    for slide in [1, 6] {
        let group = format!("/slide[{slide}]/group[1]");
        for grouped in [false, true] {
            let released;
            let (file, path) = if grouped {
                (&source, format!("{group}/table[1]"))
            } else {
                released = set(&source, &group, &["ungroup=true"]);
                (&released, format!("/slide[{slide}]/table[1]"))
            };
            let set_item = |suffix: &str, key, value| {
                let mut item = BatchItem::new("set");
                item.path = Some(format!("{path}/{suffix}").into());
                item.props = Some(Props::from_wire([(key, value)]));
                item
            };
            let mut items = vec![set_item("tr[1]/tc[1]", "rowspan", "2")];
            for kind in ["tr", "col"] {
                let mut item = BatchItem::new("add");
                item.parent = Some(path.clone().into());
                item.kind = Some(kind.into());
                item.index = Some(1);
                items.push(item);
                let mut remove = BatchItem::new("remove");
                remove.path = Some(format!("{path}/{kind}[2]").into());
                items.push(remove);
            }
            items.push(set_item("tr[2]", "height", "64pt"));
            items.push(set_item("col[1]", "width", "90pt"));
            let mut single = file.apply(&items[0]).unwrap();
            for item in &items[1..] {
                single = single.file().apply(item).unwrap();
            }
            for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                let batch = file.batch(&items, mode).unwrap();
                let next = batch.file();
                assert!(next.to_bytes().unwrap() == single.file().to_bytes().unwrap());
                assert!(
                    batch
                        .patch()
                        .inverse()
                        .apply(next)
                        .unwrap()
                        .to_bytes()
                        .unwrap()
                        == file.to_bytes().unwrap()
                );
                assert_eq!(super::props(next, &path)["columns"], "4");
                let cell = format!("{path}/tr[1]/tc[1]");
                assert_eq!(super::props(next, &cell)["rowspan"], "2");
                assert_eq!(super::text(next, &cell), "r1c1\rr2c1");
                same(next, &cell, &["rowspan=2"]);
                same(next, &format!("{path}/tr[2]"), &["height=64pt"]);
                same(next, &format!("{path}/col[1]"), &["width=90pt"]);
            }
        }
    }
}

#[test]
fn whole_table_height_scales_the_native_minimum_heights() {
    let file = open(GRIDS);
    let path = "/slide[2]/table[1]";
    let next = set(&file, path, &["height=300pt"]);
    let data = properties(&next, 2, None);
    assert_eq!(&data[18..], &600i32.to_le_bytes().repeat(4));
    same(&next, path, &["height=300pt"]);
}

#[test]
fn a_frame_only_resize_needs_one_repair_even_if_the_height_matches() {
    let path = "/slide[2]/table[1]";
    let resized = set(&open(GRIDS), path, &["height=300pt"]);
    let rows = properties(&resized, 2, None);
    let mut bytes = resized.to_bytes().unwrap();
    let at = bytes.windows(rows.len()).rposition(|r| r == rows).unwrap();
    // Restore just the old row minimums, leaving the frame at 300 pt.
    bytes[at + 18..at + rows.len()].copy_from_slice(&315i32.to_le_bytes().repeat(4));
    let stale = litchi_ops::open_bytes(bytes).unwrap();
    assert_ne!(properties(&stale, 2, None), rows);
    for fields in [
        ["name=Repaired", "height=300pt"],
        ["height=300pt", "name=Repaired"],
    ] {
        let next = set(&stale, path, &fields);
        assert_eq!(properties(&next, 2, None), rows);
        same(&next, path, &fields);
    }
}

#[test]
fn groups_that_count_in_emus_keep_row_heights_in_slide_units() {
    use litchi_ops::{BatchMode, Props};
    use litchi_ppt::odraw::{Kind, RecordKind};
    let source = open("ole/ppt/scaled-tables.ppt");
    // PowerPoint writes the children of a group in EMUs. The fixture uses
    // slide master units for the grouped tables on slides 1 and 6.
    let bounds = [378i32, 945, 4787, 2142];
    let record = |head: [u8; 8]| [&head[..], &bounds.map(i32::to_le_bytes).concat()].concat();
    let group = record([1, 0, 9, 0xf0, 16, 0, 0, 0]);
    let child = record([0, 0, 0xf, 0xf0, 16, 0, 0, 0]);
    let emus = bounds.map(|v| (v * 3175 / 2).to_le_bytes()).concat();
    let mut bytes = source.to_bytes().unwrap();
    let find = |bytes: &[u8], record: &[u8]| -> Vec<usize> {
        let hits = bytes.windows(record.len()).enumerate();
        hits.filter(|(_, v)| *v == record).map(|(i, _)| i).collect()
    };
    let owners = find(&bytes, &group);
    for at in find(&bytes, &child) {
        // The grouped table repeats the bounds of its group.
        let owner = owners[owners.iter().rposition(|&v| v < at).unwrap() - 1];
        for start in [at, owner] {
            bytes[start + 8..start + 24].copy_from_slice(&emus);
        }
    }
    let emus = litchi_ops::open_bytes(bytes).unwrap();
    let data = |file: &File, n: usize| {
        let package = litchi_ppt::Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
        let reader = package.presentation().unwrap();
        let slide = reader.slide_at(n - 1).unwrap().unwrap();
        let drawing = slide.officeart_drawing().unwrap().unwrap();
        let mut shapes = drawing.shapes().iter().flat_map(|s| s.children());
        let table = shapes.find(|s| s.kind() == Kind::Table).unwrap();
        let opt = table.meta().find(RecordKind::TertiaryOpt).unwrap();
        opt.unwrap().data().to_vec()
    };
    for n in [1, 6] {
        let table = format!("/slide[{n}]/group[1]/table[1]");
        for (suffix, key, value) in [
            ("/tr[2]", "height", "64pt"),
            ("/col[1]", "width", "90pt"),
            ("", "height", "300pt"),
            ("", "rowHeight", "50pt"),
            ("/tr[1]/tc[1]", "rowspan", "2"),
            ("/tr[1]/tc[1]/paragraph[1]/run[1]", "text", "Updated"),
        ] {
            let path = format!("{table}{suffix}");
            let mut item = litchi_ops::BatchItem::new("set");
            item.path = Some(path.clone().into());
            item.props = Some(Props::from_wire([(key, value)]));
            let edit = emus.batch(&[item], BatchMode::Atomic).unwrap();
            same(edit.file(), &path, &[&format!("{key}={value}")]);
            let undone = edit.patch().inverse().apply(edit.file()).unwrap();
            assert!(undone.to_bytes().unwrap() == emus.to_bytes().unwrap());
            let plain = set(&source, &path, &[&format!("{key}={value}")]);
            let (actual, expected) = (data(edit.file(), n), data(&plain, n));
            assert_eq!(actual[18..36], expected[18..36], "{path} {key}");
            let xml = |data: &[u8]| {
                let at = data.windows(4).position(|w| w == b"PK\x03\x04").unwrap();
                let reader = litchi_opc::phys_pkg::PhysPkgReader::new(
                    &data[at..],
                    litchi_opc::SourceLimits::default(),
                );
                String::from_utf8(reader.unwrap().read_member("drs/e2oDoc.xml").unwrap()).unwrap()
            };
            let sizes = |xml: &str| -> Vec<i64> {
                let marks = ["cx=\"", "cy=\"", "<a:gridCol w=\"", "<a:tr h=\""];
                let hits = marks.iter().flat_map(|m| xml.split(m).skip(1));
                hits.map(|v| v.split('"').next().unwrap().parse().unwrap())
                    .collect()
            };
            let (actual, expected) = (sizes(&xml(&actual)), sizes(&xml(&expected)));
            assert_eq!(actual.len(), expected.len());
            assert!(
                actual
                    .iter()
                    .zip(&expected)
                    .all(|(a, b)| a.abs_diff(*b) < 6000),
                "{path} {key}: {actual:?} {expected:?}"
            );
        }
    }
}

//! Embedded files keep their identity across worksheet grid edits.
use super::*;

const INSERT_ROW: &str = r#"{"command":"add","parent":"/Sheet1","type":"row","index":0}"#;
const INSERT_COL: &str = r#"{"command":"add","parent":"/Sheet1","type":"column","index":0}"#;
const UP: &str = r#"{"command":"remove","path":"/Sheet1/B1","props":{"shift":"up"}}"#;
const LEFT: &str = r#"{"command":"remove","path":"/Sheet1/A2","props":{"shift":"left"}}"#;

fn check(file: &File, command: &str, expected: &str) {
    let before = file.to_bytes().unwrap();
    let data = content(file);
    let input = format!("[{command}]");
    let items = batch::from_bytes(input.as_bytes(), &Default::default()).unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = file
            .batch_with(
                &items,
                &batch::Options::new()
                    .mode(mode)
                    .unsupported(batch::Unsupported::Warn),
            )
            .unwrap();
        assert!(
            result
                .value()
                .iter()
                .all(|r| matches!(r, ItemResult::Applied(item) if item.warnings.is_empty()))
        );
        let edited = result.file();
        assert_eq!(prop(edited, PATH, "anchor"), expected, "{command}");
        assert_eq!(content(edited), data);
        assert!(
            result
                .patch()
                .inverse()
                .apply(edited)
                .unwrap()
                .to_bytes()
                .unwrap()
                == before
        );
        let replay = blank().batch(edited.dump().unwrap().items(), mode).unwrap();
        assert_eq!(prop(replay.file(), PATH, "anchor"), expected);
        assert_eq!(content(replay.file()), data);
    }
    if items.len() == 1 {
        let edit = file.apply(&items[0]).unwrap();
        assert_eq!(prop(edit.file(), PATH, "anchor"), expected);
    }
}

#[test]
fn move_one_cell_anchors_without_resizing_them() {
    let file = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    check(&file, INSERT_ROW, "B3:F8");
    check(&file, INSERT_COL, "C2:G7");
    check(&file, UP, "B1:F6");
    check(&file, LEFT, "A2:E7");
    check(
        &file,
        r#"{"command":"remove","path":"/Sheet1/1:1"}"#,
        "B1:F6",
    );
    check(
        &file,
        r#"{"command":"remove","path":"/Sheet1/A:A"}"#,
        "A2:E7",
    );
    let commands = format!("{INSERT_ROW},{INSERT_COL}");
    check(&file, &commands, "C3:G8");
    let shifted = run(&file, &format!("[{commands}]"), BatchMode::Atomic);
    assert!(
        xml(&shifted, "/xl/drawings/vmlDrawing1.vml")
            .contains("<x:Anchor>2, 0, 2, 0, 7, 0, 8, 0</x:Anchor>")
    );
    for part in ["/xl/worksheets/sheet1.xml", "/xl/drawings/drawing1.xml"] {
        let body = xml(&shifted, part);
        assert!(
            body.contains("<xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row>")
        );
        assert!(
            body.contains("<xdr:col>7</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row>")
        );
    }
}

#[test]
fn excel_files_with_shared_previews_and_legacy_pictures() {
    for (name, expected) in [("bug64512_embed", "C3:F5"), ("WithEmbeded", "B6:G12")] {
        let file = litchi_ops::open(format!(
            "{}/../../test-data/poi/test-data/spreadsheet/{name}.xlsx",
            env!("CARGO_MANIFEST_DIR")
        ))
        .unwrap();
        check(&file, &format!("{INSERT_ROW},{INSERT_COL}"), expected);
        let shifted = run(
            &file,
            &format!("[{INSERT_ROW},{INSERT_COL}]"),
            BatchMode::Atomic,
        );
        let vml = xml(&shifted, "/xl/drawings/vmlDrawing1.vml");
        if name == "WithEmbeded" {
            assert!(vml.contains("1, 0, 5, 0, 6, 1, 11, 1"));
            assert!(shifted.dump().unwrap().warnings().iter().any(|w| {
                w.message().contains("/sheet[1]/ole[1]") && w.message().contains("anchor offsets")
            }));
        } else {
            assert_eq!(prop(&shifted, "/Sheet1/ole[2]", "anchor"), "C7:F9");
            assert!(
                xml(&shifted, "/xl/drawings/drawing1.xml")
                    .contains("<xdr:rowOff>156210</xdr:rowOff>")
            );
        }
    }
}

fn placement(file: &File, resize: bool) -> File {
    let worksheet = worksheet::change_part(file, "xl/worksheets/sheet1.xml", |s| {
        s.replace(
            r#" moveWithCells="1""#,
            if resize {
                r#" moveWithCells="1" sizeWithCells="1""#
            } else {
                ""
            },
        )
    });
    let drawing = worksheet::change_part(&worksheet, "xl/drawings/drawing1.xml", |s| {
        s.replace(
            r#" editAs="oneCell""#,
            if resize { "" } else { r#" editAs="absolute""# },
        )
    });
    worksheet::change_part(&drawing, "xl/drawings/vmlDrawing1.vml", |s| {
        s.replace(
            "<x:SizeWithCells/>",
            if resize {
                ""
            } else {
                "<x:MoveWithCells/><x:SizeWithCells/>"
            },
        )
    })
}

#[test]
fn fixed_and_resizable_attachments_follow_excel_placement() {
    let file = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    let resizable = placement(&file, true);
    let fixed = placement(&file, false);
    check(&fixed, INSERT_ROW, "B2:F7");
    check(&resizable, &INSERT_ROW.replace(":0", ":4"), "B2:F8");
    check(&resizable, &INSERT_COL.replace(":0", ":6"), "B2:F7");
    check(
        &resizable,
        r#"{"command":"remove","path":"/Sheet1/3:4"}"#,
        "B2:F5",
    );
    check(
        &resizable,
        r#"{"command":"remove","path":"/Sheet1/B1:F1","props":{"shift":"up"}}"#,
        "B1:F6",
    );
    let before = resizable.to_bytes().unwrap();
    assert!(resizable.remove("/Sheet1/2:7").is_err());
    assert!(resizable.to_bytes().unwrap() == before);
}

#[test]
fn a_shape_beside_an_attachment_still_follows_a_cell_shift() {
    let sheet = blank()
        .add(
            "/Sheet1",
            NewNode::wire("shape")
                .prop(Key::wire("geometry"), "rect")
                .prop(Key::wire("x"), 1)
                .prop(Key::wire("y"), 8)
                .prop(Key::wire("width"), 1),
        )
        .unwrap()
        .file;
    let shifted = run(&sheet, &format!("[{ADD},{UP}]"), BatchMode::Atomic);
    assert_eq!(prop(&shifted, PATH, "anchor"), "B1:F6");
    assert_eq!(prop(&shifted, "/Sheet1/shape[1]", "y"), "7");
}

#[test]
fn a_taller_row_changes_the_far_marker_but_not_the_objects_height() {
    let file = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    let edited = run(
        &file,
        r#"[{"command":"add","parent":"/Sheet1","type":"row","index":2,"props":{"height":"30pt"}}]"#,
        BatchMode::Atomic,
    );
    assert_eq!(prop(&edited, PATH, "anchor"), "B2:F6");
    assert!(xml(&edited, "/xl/drawings/vmlDrawing1.vml").contains("height:90pt"));
}

#[test]
fn an_inserted_column_is_visible_at_all_three_placements() {
    let source = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    for (book, expected) in [
        (placement(&source, true), "C2:G7"),
        (placement(&source, false), "B2:F7"),
        (source, "C2:G7"),
    ] {
        let moved = run(&book, &format!("[{INSERT_COL}]"), BatchMode::Atomic);
        let sheet = xml(&moved, "/xl/worksheets/sheet1.xml");
        assert!(
            sheet.contains(r#"<col min="1" max="1" width="9.140625"/>"#),
            "{sheet}"
        );
        assert_eq!(prop(&moved, PATH, "anchor"), expected);
    }
}

#[test]
fn hidden_attachments_do_not_block_edits_or_lose_their_markers() {
    for (attrs, insert, delete, near, far) in [
        (
            r#"{"command":"set","path":"/Sheet1/row[4]","props":{"hidden":true}},{"command":"set","path":"/Sheet1/row[5]","props":{"hidden":true}}"#,
            INSERT_ROW,
            "/Sheet1/1:1",
            "B5:C6",
            "B3:C4",
        ),
        (
            r#"{"command":"set","path":"/Sheet1/col[B]","props":{"hidden":true}},{"command":"set","path":"/Sheet1/col[C]","props":{"hidden":true}}"#,
            INSERT_COL,
            "/Sheet1/A:A",
            "C4:D5",
            "A4:B5",
        ),
    ] {
        let file = run(
            &blank(),
            &format!(
                r#"[{},{{"command":"set","path":"/Sheet1/F8","props":{{"value":1}}}},{attrs}]"#,
                ADD.replace("B2:F7", "B4:C5")
            ),
            BatchMode::Atomic,
        );
        for (i, book) in [
            file.clone(),
            placement(&file, true),
            placement(&file, false),
        ]
        .iter()
        .enumerate()
        {
            let before = book.to_bytes().unwrap();
            for (command, expected) in [
                (INSERT_ROW.replace(":0", ":14"), "B4:C5"),
                (UP.replace("B1", "F1:F3"), "B4:C5"),
                (insert.to_owned(), near),
                (format!(r#"{{"command":"remove","path":"{delete}"}}"#), far),
            ] {
                let input = format!("[{command}]");
                let items = batch::from_bytes(input.as_bytes(), &Default::default()).unwrap();
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let edit = book.batch(&items, mode).unwrap();
                    assert!(matches!(&edit.value()[0], ItemResult::Applied(_)));
                    let after = edit.file();
                    assert_eq!(content(after), content(book));
                    if i != 2 || expected == "B4:C5" {
                        assert_eq!(prop(after, PATH, "anchor"), expected);
                    } else {
                        let vml = xml(after, "/xl/drawings/vmlDrawing1.vml");
                        assert!(vml.contains("margin-left:48pt;margin-top:45pt"), "{vml}");
                    }
                    assert!(
                        edit.patch()
                            .inverse()
                            .apply(after)
                            .unwrap()
                            .to_bytes()
                            .unwrap()
                            == before
                    );
                }
            }
        }
    }
}

#[test]
fn a_hidden_start_keeps_its_offset_without_adding_to_the_height() {
    let file = run(
        &blank(),
        &format!(
            r#"[{},{{"command":"set","path":"/Sheet1/row[4]","props":{{"hidden":true}}}},{{"command":"set","path":"/Sheet1/row[5]","props":{{"hidden":true}}}}]"#,
            ADD.replace("B2:F7", "B4:C5")
        ),
        BatchMode::Atomic,
    );
    let file = worksheet::change_part(&file, "xl/worksheets/sheet1.xml", |s| {
        s.replacen("<xdr:rowOff>0", "<xdr:rowOff>47625", 1)
    });
    let edited = run(&file, &format!("[{INSERT_ROW}]"), BatchMode::Atomic);
    let vml = xml(&edited, "/xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("height:0pt") && vml.contains("1, 0, 4, 5, 3, 0, 6, 0"),
        "{vml}"
    );
}

#[test]
fn refusals_locate_the_affected_attachment_among_siblings() {
    let book = run(
        &blank(),
        &format!("[{},{}]", ADD.replace("B2:F7", "H10:H11"), ADD),
        BatchMode::Atomic,
    );
    let sized = placement(&book, true);
    let edge = book
        .set("/Sheet1/ole[2]", props! {Key::wire("anchor")=>"XFB2:XFD3"})
        .unwrap();
    let damaged = worksheet::change_part(&book, "xl/drawings/vmlDrawing1.vml", |s| {
        s.replace("_x0000_s1026", "_x0000_s1099")
    });
    for (file, command) in [
        (&sized, r#"{"command":"remove","path":"/Sheet1/2:7"}"#),
        (
            &sized,
            r#"{"command":"remove","path":"/Sheet1/B2:F7","props":{"sHiFt":"up"}}"#,
        ),
        (&edge, INSERT_COL),
        (&damaged, INSERT_ROW),
    ] {
        let input = format!("[{command}]");
        let items = batch::from_bytes(input.as_bytes(), &Default::default()).unwrap();
        let err = file.apply(&items[0]).err().unwrap();
        assert!(err.message().contains("/Sheet1/ole[2]"), "{err}");
        if command.contains("sHiFt") {
            assert_eq!(err.property_wire(), Some("sHiFt"));
        }
    }
}

fn with_picture() -> File {
    let shape=blank().add("/Sheet1",NewNode::wire("picture")
        .prop(Key::wire("src"),"data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==")
        .prop(Key::wire("anchor"),"J4:K6")).unwrap().file;
    let shape = worksheet::change_part(&shape, "xl/drawings/drawing1.xml", |s| {
        s.replace(r#"editAs="oneCell""#, r#"editAs="twoCell""#)
    });
    run(&shape, &format!("[{ADD}]"), BatchMode::Atomic)
}

#[test]
fn line_refusals_name_the_picture_beside_the_attachment() {
    let book = with_picture();
    for command in [INSERT_ROW, INSERT_COL] {
        let input = format!("[{command}]");
        let items = batch::from_bytes(input.as_bytes(), &Default::default()).unwrap();
        let err = book.apply(&items[0]).err().unwrap();
        assert!(
            err.message().contains("picture") && !err.message().contains("control"),
            "{err}"
        );
    }
}

#[test]
fn picture_shift_refusals_name_the_drawing_part() {
    let book = with_picture();
    let command = br#"[{"command":"remove","path":"/Sheet1/J3:K8","props":{"sHiFt":"up"}}]"#;
    let items = batch::from_bytes(command, &Default::default()).unwrap();
    let err = book.apply(&items[0]).err().unwrap();
    assert_eq!(err.property_wire(), Some("sHiFt"));
    assert!(err.message().contains("/xl/drawings/drawing1.xml"), "{err}");
}

#[test]
fn legacy_placement_respects_explicit_false_flags() {
    let source = litchi_ops::open(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../test-data/poi/test-data/spreadsheet/WithEmbeded.xlsx"
    ))
    .unwrap();
    for (flags, after) in [
        (
            "<x:MoveWithCells>False</x:MoveWithCells><x:SizeWithCells>True</x:SizeWithCells>",
            "A6:F12",
        ),
        (
            "<x:MoveWithCells>False</x:MoveWithCells><x:SizeWithCells>False</x:SizeWithCells>",
            "A6:F13",
        ),
        (
            "<x:MoveWithCells>True</x:MoveWithCells><x:SizeWithCells/>",
            "A5:F11",
        ),
    ] {
        let book = worksheet::change_part(&source, "xl/drawings/vmlDrawing1.vml", |s| {
            s.replace("<x:SizeWithCells/>", flags)
        });
        let edited = run(
            &book,
            &format!("[{INSERT_ROW},{}]", INSERT_ROW.replace(":0", ":7")),
            BatchMode::Atomic,
        );
        assert_eq!(prop(&edited, PATH, "anchor"), after, "{flags}");
    }
}

#[test]
fn physical_heights_use_excels_displayed_row_pixels() {
    let book = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    let file = book
        .set("/Sheet1/row[1]", props! {Key::wire("height")=>"20pt"})
        .unwrap()
        .set("/Sheet1/row[3]", props! {Key::wire("height")=>"17pt"})
        .unwrap();
    let moved = run(&file, &format!("[{INSERT_ROW}]"), BatchMode::Atomic);
    let vml = xml(&moved, "/xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("margin-top:34.5pt") && vml.contains("height:91.5pt"),
        "{vml}"
    );
    let fixed = run(
        &placement(&file, false),
        &format!("[{INSERT_ROW}]"),
        BatchMode::Atomic,
    );
    assert!(xml(&fixed, "/xl/worksheets/sheet1.xml").contains("<xdr:rowOff>57150</xdr:rowOff>"));
}

#[test]
fn default_row_heights_are_rounded_before_summing() {
    let book = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    let book = worksheet::change_part(&book, "xl/worksheets/sheet1.xml", |s| {
        s.replace(
            "<sheetData",
            r#"<sheetFormatPr defaultRowHeight="20" customHeight="1"/><sheetData"#,
        )
    });
    let moved = run(&book, &format!("[{INSERT_ROW}]"), BatchMode::Atomic);
    let vml = xml(&moved, "/xl/drawings/vmlDrawing1.vml");
    assert!(
        vml.contains("margin-top:39pt") && vml.contains("height:117pt"),
        "{vml}"
    );
}

#[test]
fn zero_base_column_width_uses_the_same_default_for_anchors_and_insertions() {
    let book = run(&blank(), &format!("[{ADD}]"), BatchMode::Atomic);
    let book = worksheet::change_part(&book, "xl/worksheets/sheet1.xml", |s| {
        s.replace(
            "<sheetData",
            r#"<sheetFormatPr baseColWidth="0" defaultRowHeight="15"/><sheetData"#,
        )
    });
    for file in [&book, &placement(&book, false)] {
        let moved = run(
            file,
            r#"[{"command":"add","parent":"/Sheet1","type":"column","index":3}]"#,
            BatchMode::Atomic,
        );
        assert_eq!(prop(&moved, PATH, "anchor"), "B2:F7");
    }
    let fixed = run(
        &placement(&book, false),
        &format!("[{INSERT_COL}]"),
        BatchMode::Atomic,
    );
    assert_eq!(prop(&fixed, PATH, "anchor"), "B2:F7");
}

#[path = "grid/offsets.rs"]
mod offsets;

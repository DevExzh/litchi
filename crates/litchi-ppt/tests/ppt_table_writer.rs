//! Integration tests for PPT table authoring: tables written by `Builder`
//! must round-trip through the table extraction APIs after save/reopen.

use litchi_ppt::raw::Reader;
use litchi_ppt::writer::{Builder, Table};
use std::io::Cursor;

fn write(writer: &mut Builder) -> Vec<u8> {
    let mut output = Cursor::new(Vec::new());
    litchi_ppt::raw::encode(writer, &mut output).unwrap();
    output.into_inner()
}

fn reopen(bytes: Vec<u8>) -> Reader<Cursor<Vec<u8>>> {
    Reader::from_reader(Cursor::new(bytes)).unwrap()
}

#[test]
fn authored_2x3_table_round_trips_with_cell_text() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();

    let mut table = Table::new(2, 3).unwrap();
    let texts = [["A1", "B1", "C1"], ["A2", "B2", "C2"]];
    for (row, row_texts) in texts.iter().enumerate() {
        for (column, text) in row_texts.iter().enumerate() {
            table.set_cell_text(row, column, *text).unwrap();
        }
    }
    writer.add_table(slide, 72, 72, table).unwrap();

    let mut package = reopen(write(&mut writer));
    let presentation = package.presentation().unwrap();
    let slides = presentation.slides().unwrap();
    assert_eq!(slides.len(), 1);

    let shapes = slides[0].shapes().unwrap();
    assert_eq!(shapes.len(), 1);
    let read_table = shapes[0].as_table().expect("table group");
    assert_eq!(read_table.rows(), 2);
    assert_eq!(read_table.columns(), 3);
    for (row, row_texts) in texts.iter().enumerate() {
        for (column, text) in row_texts.iter().enumerate() {
            assert_eq!(read_table.cell(row, column), Some(*text));
        }
    }
}

#[test]
fn table_coexists_with_other_shapes() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();

    writer.add_rectangle(slide, 10, 10, 100, 50).unwrap();
    writer
        .add_textbox(slide, 10, 300, 300, 50, "caption")
        .unwrap();

    let mut table = Table::new(2, 2).unwrap();
    table.set_cell_text(0, 0, "x").unwrap();
    table.set_cell_text(1, 1, "y").unwrap();
    writer.add_table(slide, 50, 100, table).unwrap();

    let mut package = reopen(write(&mut writer));
    let presentation = package.presentation().unwrap();
    let slides = presentation.slides().unwrap();
    let shapes = slides[0].shapes().unwrap();

    let tables: Vec<_> = shapes.iter().filter_map(|shape| shape.as_table()).collect();
    assert_eq!(tables.len(), 1);
    assert_eq!((tables[0].rows(), tables[0].columns()), (2, 2));
    assert_eq!(tables[0].cell(0, 0), Some("x"));
    assert_eq!(tables[0].cell(1, 1), Some("y"));

    // The non-table shapes survive alongside the table.
    let texts: Vec<String> = shapes
        .iter()
        .filter_map(|shape| shape.text().ok())
        .collect();
    assert!(texts.iter().any(|text| text.contains("caption")));
}

#[test]
fn multiple_tables_on_one_slide_round_trip() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();

    let mut first = Table::new(1, 2).unwrap();
    first.set_cell_text(0, 0, "one").unwrap();
    first.set_cell_text(0, 1, "two").unwrap();
    writer.add_table(slide, 20, 20, first).unwrap();

    let mut second = Table::new(3, 1).unwrap();
    second.set_cell_text(2, 0, "tail").unwrap();
    writer.add_table(slide, 20, 200, second).unwrap();

    let mut package = reopen(write(&mut writer));
    let presentation = package.presentation().unwrap();
    let slides = presentation.slides().unwrap();
    let shapes = slides[0].shapes().unwrap();

    let tables: Vec<_> = shapes.iter().filter_map(|shape| shape.as_table()).collect();
    assert_eq!(tables.len(), 2);
    assert_eq!((tables[0].rows(), tables[0].columns()), (1, 2));
    assert_eq!(tables[0].cell(0, 1), Some("two"));
    assert_eq!((tables[1].rows(), tables[1].columns()), (3, 1));
    assert_eq!(tables[1].cell(2, 0), Some("tail"));
}

#[test]
fn unicode_cell_text_round_trips() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();

    let mut table = Table::new(1, 1).unwrap();
    table.set_cell_text(0, 0, "表格 Zelle").unwrap();
    writer.add_table(slide, 10, 10, table).unwrap();

    let mut package = reopen(write(&mut writer));
    let presentation = package.presentation().unwrap();
    let slides = presentation.slides().unwrap();
    let shapes = slides[0].shapes().unwrap();
    let read_table = shapes[0].as_table().expect("table group");
    assert_eq!(read_table.cell(0, 0), Some("表格 Zelle"));
}

#[test]
fn custom_cell_dimensions_round_trip_to_bounds() {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();

    let mut table = Table::new(2, 2).unwrap();
    table.set_column_width(0, 120).unwrap();
    table.set_column_width(1, 80).unwrap();
    table.set_row_height(0, 50).unwrap();
    table.set_row_height(1, 30).unwrap();
    table.set_cell_text(0, 0, "anchor").unwrap();
    writer.add_table(slide, 72, 36, table).unwrap();

    let mut package = reopen(write(&mut writer));
    let presentation = package.presentation().unwrap();
    let slides = presentation.slides().unwrap();
    let shapes = slides[0].shapes().unwrap();
    let read_table = shapes[0].as_table().expect("table group");

    // PPT master units: 8 per point. Table at (72pt, 36pt) -> (576, 288);
    // 200pt x 80pt grid -> 1600 x 640 master units.
    assert_eq!((read_table.left(), read_table.top()), (576, 288));
    assert_eq!((read_table.width(), read_table.height()), (1600, 640));
}

#[test]
fn edits_keep_merged_cells_and_dividers_at_grid_edges() {
    use litchi_ppt::{
        Package,
        package::edit::{Position, Target},
        slide_order::TableChange::*,
        writer::table::{CellBorder, CellBorderSide},
    };
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    let mut table = Table::new(3, 3).unwrap();
    table.merge_cells(0, 0, 2, 1).unwrap();
    table.merge_cells(2, 1, 1, 2).unwrap();
    table.set_cell_text(0, 0, "Tall").unwrap();
    table.set_cell_text(2, 1, "Wide").unwrap();
    table.set_cell_fill_rgb(0, 0, 0x123456).unwrap();
    table
        .set_cell_border(
            0,
            0,
            CellBorderSide::Right,
            CellBorder {
                color: 0x336699,
                width_pt: 2,
            },
        )
        .unwrap();
    writer.add_table(slide, 32, 24, table).unwrap();
    let source = writer.build().unwrap();
    let p = Position::new;
    let target = Target::new(p(0), p(0));
    let mut edit = source.edit().unwrap();
    assert!(
        edit.insert_table_row(target, p(1), None, &["hidden"])
            .is_err()
    );
    assert!(
        edit.insert_table_column(target, p(2), None, "hidden")
            .is_err()
    );
    assert_eq!(edit.operation_count(), 0);
    let mut across = source.edit().unwrap();
    across.change_table(target, InsertRow(p(1))).unwrap();
    across.change_table(target, InsertColumn(p(2))).unwrap();
    let larger = across.commit().unwrap().into_package();
    let view = larger.presentation().unwrap();
    let page = view.slide_at(0).unwrap().unwrap();
    let expanded = page.shapes().unwrap()[0].as_table().unwrap();
    assert_eq!(expanded.cell_span(0, 0), Some((1, 3)));
    assert_eq!(expanded.cell_span(3, 1), Some((3, 1)));
    assert_eq!(expanded.column_widths(), [600; 4]);
    assert_eq!(expanded.cell(3, 1), Some("Wide"));
    edit.insert_table_row(target, p(0), Some(200), &["Top"])
        .unwrap();
    edit.insert_table_column(target, p(1), Some(400), "New")
        .unwrap();
    let bytes = edit.commit().unwrap().patch().after().to_vec();
    let deck = Package::from_bytes(&bytes).unwrap();
    assert_eq!(deck.to_bytes().unwrap(), bytes);
    let presentation = deck.presentation().unwrap();
    let slide = presentation.slide_at(0).unwrap().unwrap();
    let grid = slide.shapes().unwrap()[0].as_table().unwrap();
    assert_eq!(grid.column_widths(), [800, 400, 800, 800]);
    assert_eq!(grid.row_heights(), [200, 320, 320, 320]);
    assert_eq!(grid.cell_span(1, 0), Some((1, 2)));
    assert_eq!(grid.cell_span(3, 2), Some((2, 1)));
    assert_eq!(grid.cell(0, 0), Some("Top"));
    assert_eq!(grid.cell(3, 1), Some("New"));
    let id = grid.cell_shape_id(1, 0);
    let mut edit = deck.edit().unwrap();
    edit.change_table(target, RemoveRow(p(1))).unwrap();
    edit.change_table(target, RemoveColumn(p(3))).unwrap();
    let after = edit.commit().unwrap();
    let mut reader = reopen(after.patch().after().to_vec());
    let presentation = reader.presentation().unwrap();
    let slides = presentation.slides().unwrap();
    let grid = slides[0].shapes().unwrap()[0].as_table().unwrap();
    assert_eq!((grid.width(), grid.height()), (2000, 840));
    assert_eq!(grid.cell_shape_id(1, 0), id);
    assert_eq!(grid.cell_span(1, 0), Some((1, 1)));
    assert_eq!(grid.cell(1, 0), Some("Tall"));
    assert_eq!(grid.cell(2, 2), Some("Wide"));
}

#[test]
fn removing_a_row_preserves_distinct_borders_at_the_join() {
    use litchi_ppt::{
        Package, RecordType,
        package::edit::{Position, Target},
        slide_order::TableChange,
        writer::table::{CellBorder, CellBorderSide},
    };
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    let mut table = Table::new(3, 1).unwrap();
    for (row, side, color) in [
        (0, CellBorderSide::Bottom, 0x774422),
        (2, CellBorderSide::Top, 0x226699),
    ] {
        table
            .set_cell_border(row, 0, side, CellBorder { color, width_pt: 2 })
            .unwrap();
    }
    writer.add_table(slide, 12, 24, table).unwrap();
    let source = writer.build().unwrap();
    let p = Position::new;
    let mut edit = source.edit().unwrap();
    edit.change_table(Target::new(p(0), p(0)), TableChange::RemoveRow(p(1)))
        .unwrap();
    let deck = Package::from_bytes(edit.commit().unwrap().patch().after()).unwrap();
    let drawing = |deck: &Package| {
        deck.presentation()
            .unwrap()
            .slide_at(0)
            .unwrap()
            .unwrap()
            .record()
            .find_child(RecordType::PPDrawing)
            .unwrap()
            .data
            .as_slice()
            .to_vec()
    };
    let bytes = drawing(&deck);
    for color in [0x774422u32, 0x226699] {
        assert!(bytes.windows(4).any(|v| v == color.to_le_bytes()));
    }
    let mut unrelated = deck.edit().unwrap();
    unrelated.set_slide_hidden(p(0), true).unwrap();
    let hidden = Package::from_bytes(unrelated.commit().unwrap().patch().after()).unwrap();
    assert_eq!(drawing(&hidden), bytes);
}

#[test]
fn inserted_cells_allow_slide_duplication_and_retain_the_gradient() {
    use litchi_ppt::{
        Package, RecordType,
        package::edit::{Position, Target},
        slide_order::TableChange::*,
    };
    let p = Position::new;
    let target = Target::new(p(0), p(0));
    for bytes in [
        &include_bytes!("../../../test-data/ole/ppt/table-options.ppt")[..],
        &include_bytes!("../../../test-data/ole/ppt/table-gradient.ppt")[..],
    ] {
        let source = Package::from_bytes(bytes).unwrap();
        for change in [InsertRow(p(1)), InsertColumn(p(1))] {
            let mut edit = source.edit().unwrap();
            edit.change_table(target, change).unwrap();
            let after = Package::from_bytes(edit.commit().unwrap().patch().after()).unwrap();
            let mut edit = after.edit().unwrap();
            edit.duplicate_slide(p(0), p(1)).unwrap();
            let copied = Package::from_bytes(edit.commit().unwrap().patch().after()).unwrap();
            let presentation = copied.presentation().unwrap();
            let slide = presentation.slide_at(1).unwrap().unwrap();
            let grid = slide.shapes().unwrap()[0].as_table().unwrap();
            assert_eq!(grid.rows() * grid.columns(), 20);
            let angle = [0x8b, 1, 0, 0, 0xa6, 0xff];
            if bytes.windows(6).any(|v| v == angle) {
                let drawing = slide.record().find_child(RecordType::PPDrawing).unwrap();
                assert_eq!(
                    drawing
                        .data
                        .as_slice()
                        .windows(6)
                        .filter(|v| *v == angle)
                        .count(),
                    20
                );
            }
        }
    }
}

#[test]
fn insertion_checks_the_resulting_grid_even_when_few_shapes_are_needed() {
    use litchi_ppt::{
        package::edit::{Position, Target},
        slide_order::TableChange::*,
    };
    let p = Position::new;
    let target = Target::new(p(0), p(0));
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    let mut table = Table::new(32, 31).unwrap();
    table.merge_cells(0, 0, 31, 30).unwrap();
    writer.add_table(slide, 0, 0, table).unwrap();
    let source = writer.build().unwrap();
    let mut edit = source.edit().unwrap();
    assert!(edit.change_table(target, InsertColumn(p(31))).is_err());
    assert_eq!(edit.operation_count(), 0);
    edit.change_table(target, InsertRow(p(32))).unwrap();
    edit.change_table(target, RemoveRow(p(32))).unwrap();
    edit.commit().unwrap();
}

#[test]
fn inserted_cells_leave_out_fills_that_cannot_be_copied() {
    use litchi_ppt::{
        Package, RecordType,
        package::edit::{Position, Target},
        slide_order::TableChange::*,
    };
    let p = Position::new;
    let target = Target::new(p(0), p(0));
    // Every cell has a two-colour linear gradient.
    let source = include_bytes!("../../../test-data/ole/ppt/table-gradient.ppt");
    let kind = [0x80, 1, 4, 0, 0, 0];
    let back = [0x83, 1, 0, 0xff, 0, 0];
    let fill = [0x81, 1, 0, 0, 0xff, 0];
    let lines = [0xff, 1, 0, 0, 8, 0];
    let drawing = |package: &Package| {
        let presentation = package.presentation().unwrap();
        let slide = presentation.slide_at(0).unwrap().unwrap();
        let shapes = slide.shapes().unwrap();
        let grid = shapes[0].as_table().unwrap();
        let record = slide.record().find_child(RecordType::PPDrawing).unwrap();
        (record.data.as_slice().to_vec(), grid.rows(), grid.columns())
    };
    let count = |data: &[u8], entry: &[u8; 6]| data.windows(6).filter(|w| w == entry).count();
    // Pattern, texture, picture and background fill types, an unused
    // picture and a multi-stop shade array, each written in place.
    for (old, new) in [
        (kind, [0x80, 1, 1, 0, 0, 0]),
        (kind, [0x80, 1, 2, 0, 0, 0]),
        (kind, [0x80, 1, 3, 0, 0, 0]),
        (kind, [0x80, 1, 10, 0, 0, 0]),
        (back, [0x86, 1, 0, 0, 0, 0]),
        (back, [0x86, 0x41, 0, 0, 0, 0]),
        (back, [0x97, 0x81, 0, 0, 0, 0]),
    ] {
        let mut bytes = source.to_vec();
        let mut at = 0;
        while let Some(found) = bytes[at..].windows(6).position(|w| w == old) {
            bytes[at + found..at + found + 6].copy_from_slice(&new);
            at += found + 6;
        }
        let package = Package::from_bytes(&bytes).unwrap();
        let (before, rows, columns) = drawing(&package);
        assert!(count(&before, &new) >= rows * columns);
        for (change, added) in [
            (InsertRow(p(0)), columns),
            (InsertRow(p(1)), columns),
            (InsertRow(p(rows)), columns),
            (InsertColumn(p(0)), rows),
            (InsertColumn(p(columns)), rows),
        ] {
            let mut edit = package.edit().unwrap();
            edit.change_table(target, change).unwrap();
            let commit = edit.commit().unwrap();
            let (after, ..) = drawing(&Package::from_bytes(commit.patch().after()).unwrap());
            for entry in [&fill, &new] {
                assert_eq!(count(&after, entry), count(&before, entry));
            }
            assert_eq!(count(&after, &lines), count(&before, &lines) + added);
        }
    }
}

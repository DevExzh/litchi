//! Native table publication and retained identities.
use litchi_ppt::{
    Package,
    slide_order::{
        Position,
        TableChange::{self, *},
    },
    text_edit::Target,
    writer::{Builder, Table},
};
fn source() -> Package {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 10, 10, 240, 40, "Title").unwrap();
    let mut table = Table::new(3, 3).unwrap();
    for i in 0..3 {
        table.set_cell_text(0, i, format!("Col {i}")).unwrap();
        table.set_cell_text(i, 0, format!("Row {i}")).unwrap();
    }
    writer.add_table(slide, 72, 120, table).unwrap();
    writer.build().unwrap()
}

fn apply(package: &Package, change: TableChange) -> Package {
    let mut edit = package.edit().unwrap();
    edit.change_table(Target::new(Position::new(0), Position::new(1)), change)
        .unwrap();
    let commit = edit.commit().unwrap();
    let next = Package::from_bytes(commit.patch().after()).unwrap();
    let undo = next.apply(&commit.patch().inverse()).unwrap();
    assert!(undo.patch().after() == package.to_bytes().unwrap());
    next
}

#[test]
fn insert_and_remove_keep_unselected_text_and_shape_ids() {
    let package = source();
    let pos = Position::new(1);
    let p = apply(&package, InsertRow(pos));
    let p = apply(&p, InsertColumn(pos));
    let reader = p.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let table = slide.shapes().unwrap()[1].as_table().unwrap();
    assert_eq!((table.rows(), table.columns()), (4, 4));
    assert_eq!(table.cell(0, 3), Some("Col 2"));
    assert_eq!(table.cell(3, 0), Some("Row 2"));
    assert_eq!(table.cell(1, 2), Some(""));
    let p = apply(&p, RemoveRow(pos));
    let p = apply(&p, RemoveColumn(pos));
    let original = package.presentation().unwrap();
    let source = original.slide_at(0).unwrap().unwrap();
    let before = source.shapes().unwrap()[1].as_table().unwrap();
    let reader = p.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let after = slide.shapes().unwrap()[1].as_table().unwrap();
    for r in 0..3 {
        for c in 0..3 {
            assert_eq!(before.cell_shape_id(r, c), after.cell_shape_id(r, c));
            assert_eq!(before.cell(r, c), after.cell(r, c));
        }
    }
    assert_eq!(before.width(), after.width());
    assert_eq!(before.height(), after.height());
}

#[test]
fn merge_joins_covered_cells_and_repeats_exactly() {
    let original = source();
    let merge = |at| Merge {
        row: Position::new(at),
        column: Position::new(at),
        rows: 2,
        columns: 2,
    };
    let target = Target::new(Position::new(0), Position::new(1));
    let mut edit = original.edit().unwrap();
    for change in [
        merge(2),
        InsertColumn(Position::new(4)),
        RemoveRow(Position::new(3)),
    ] {
        assert!(edit.change_table(target, change).is_err());
    }
    assert!(edit.commit().unwrap().patch().is_noop());
    let populated = apply(&original, merge(0));
    let reader = populated.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let table = slide.shapes().unwrap()[1].as_table().unwrap();
    assert_eq!(
        table.cell(0, 0).unwrap().replace('\r', "\n"),
        "Row 0\nCol 1\nRow 1"
    );
    let merged = apply(&original, merge(1));
    let reader = merged.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let table = slide.shapes().unwrap()[1].as_table().unwrap();
    assert_eq!(table.cell_span(1, 1), Some((2, 2)));
    assert_eq!(table.cell_shape_id(2, 2), None);
    let mut edit = merged.edit().unwrap();
    edit.change_table(target, merge(1)).unwrap();
    assert!(edit.commit().unwrap().patch().is_noop());
    for (change, span) in [
        (InsertRow(Position::new(2)), (2, 3)),
        (InsertColumn(Position::new(2)), (3, 2)),
        (RemoveRow(Position::new(1)), (2, 1)),
        (RemoveColumn(Position::new(1)), (1, 2)),
    ] {
        let changed = apply(&merged, change);
        let view = changed.presentation().unwrap();
        let page = view.slide_at(0).unwrap().unwrap();
        let updated = page.shapes().unwrap()[1].as_table().unwrap();
        assert_eq!(updated.cell_span(1, 1), Some(span));
        assert_eq!(updated.cell_shape_id(1, 1), table.cell_shape_id(1, 1));
    }
}

#[test]
fn a_new_shape_cluster_does_not_block_row_removal() {
    use litchi_ppt::{Anchor, writer::ShapeKind};
    let deck = source();
    let reader = deck.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let cluster = slide.shapes().unwrap()[1].id() as usize / 1024;
    let mut bytes = deck.to_bytes().unwrap();
    let fdgg = bytes.windows(4).position(|w| w == [0, 0, 6, 0xf0]).unwrap();
    let used = fdgg + 24 + 8 * (cluster - 1) + 4;
    bytes[used..used + 4].copy_from_slice(&1024u32.to_le_bytes());
    let full = Package::from_bytes(&bytes).unwrap();
    let append = |pkg: &Package| {
        let mut edit = pkg.edit().unwrap();
        edit.append_shape(
            Position::new(0),
            ShapeKind::TextBox,
            Anchor::small(10, 20, 500, 400).unwrap(),
            "Added".into(),
        )
        .unwrap();
        edit.commit().unwrap().into_package()
    };
    let extended = append(&full);
    let smaller = apply(&extended, RemoveRow(Position::new(1)));
    let reopened = append(&smaller);
    let reader = reopened.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let shapes = slide.shapes().unwrap();
    assert_eq!(shapes[1].as_table().unwrap().cell(1, 0), Some("Row 2"));
    assert_ne!(shapes[2].id() as usize / 1024, cluster);
    assert_eq!(shapes[2].id() + 1, shapes[3].id());
}

#[test]
fn appending_across_drawing_clusters_preserves_native_grid_units() {
    let package = source();
    let mut edit = package.edit().unwrap();
    let slide = Position::new(0);
    let mut cells = vec![String::new(); 32 * 32];
    cells[1023] = "End".into();
    edit.append_table(slide, (-3, 7), &[69; 32], &[71; 32], cells)
        .unwrap();
    edit.append_table(slide, (0, 0), &[500], &[300], vec!["Next".into()])
        .unwrap();
    let commit = edit.commit().unwrap();
    let next = Package::from_bytes(commit.patch().after()).unwrap();
    let reader = next.presentation().unwrap();
    let page = reader.slide_at(0).unwrap().unwrap();
    let shapes = page.shapes().unwrap();
    let table = shapes[2].as_table().unwrap();
    assert_eq!((table.left(), table.top()), (-3, 7));
    assert_eq!(table.column_widths(), [69; 32]);
    assert_eq!(table.row_heights(), [71; 32]);
    assert_eq!(table.cell(31, 31), Some("End"));
    assert!(shapes[3].as_table().unwrap().id() > table.cell_shape_id(31, 31).unwrap());
    assert_eq!(
        next.apply(&commit.patch().inverse())
            .unwrap()
            .patch()
            .after(),
        package.to_bytes().unwrap()
    );
}

#[test]
fn added_table_cells_explicitly_disable_fill_without_changing_builder_defaults() {
    use litchi_ppt::odraw::{Kind, prop::Id};

    let package = source();
    let mut edit = package.edit().unwrap();
    let target = edit
        .append_table(
            Position::new(0),
            (0, 0),
            &[800, 800],
            &[320],
            vec!["Tea".into(), String::new()],
        )
        .unwrap();
    edit.change_table(target, InsertRow(Position::new(1)))
        .unwrap();
    let commit = edit.commit().unwrap();
    let reopened = Package::from_bytes(commit.patch().after()).unwrap();
    let reader = reopened.presentation().unwrap();
    let slide = reader.slide_at(0).unwrap().unwrap();
    let drawing = slide.officeart_drawing().unwrap().unwrap();
    let mut tables = drawing.shapes().iter().filter(|s| s.kind() == Kind::Table);
    for (count, fill) in [(9, None), (4, Some(0x0010_0000))] {
        let table = tables.next().expect("original and appended tables");
        assert_eq!(table.children().len(), count);
        for cell in table.children() {
            assert_eq!(cell.props().get_int(Id::NoFillHitTest), fill);
            // PowerPoint uses divider shapes for borders and ignores a
            // stroke on the cell rectangle. Keep the rectangle unlined.
            assert_eq!(cell.props().get_int(Id::NoLineDrawDash), Some(0x0008_0000));
        }
    }
}

#[test]
fn crossing_a_merge_preserves_formatted_paragraphs() {
    use litchi_ppt::writer::{Paragraph, TextRun};
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 0, 0, 120, 40, "Title").unwrap();
    let mut table = Table::new(3, 3).unwrap();
    table.merge_cells(0, 0, 2, 2).unwrap();
    table
        .set_cell_paragraphs(
            0,
            0,
            vec![
                Paragraph::with_runs(vec![TextRun::new("Bold").bold(), TextRun::new(" rest")]),
                Paragraph::new("Next"),
            ],
        )
        .unwrap();
    writer.add_table(slide, 72, 120, table).unwrap();
    let source = writer.build().unwrap();
    let body = |file: &Package| {
        let view = file.presentation().unwrap();
        let slide = view.slide_at(0).unwrap().unwrap();
        let table = slide.shapes().unwrap()[1].as_table().unwrap();
        slide
            .shape_text_runs(table.cell_shape_id(0, 0).unwrap())
            .unwrap()
            .unwrap()
    };
    let before = body(&source);
    assert!(before.runs().len() >= 2);
    assert_eq!(before.text(), "Bold rest\rNext");
    for change in [InsertRow, InsertColumn, RemoveRow, RemoveColumn] {
        let published = apply(&source, change(Position::new(1)));
        assert_eq!(body(&published), before);
    }
}

#[path = "table_structure/merged_bands.rs"]
mod merged_bands;

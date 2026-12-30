//! Structural edits through merges in both directions.
use super::{Builder, Package, Position, RemoveColumn, RemoveRow, Table, apply};

fn deck(table: Table) -> Package {
    let mut writer = Builder::new();
    let slide = writer.add_slide().unwrap();
    writer.add_textbox(slide, 0, 0, 120, 40, "Title").unwrap();
    writer.add_table(slide, 36, 60, table).unwrap();
    writer.build().unwrap()
}

#[test]
fn removing_a_band_through_a_rectangle_deletes_every_anchor_in_it() {
    for row_band in [true, false] {
        let (row, col, height, width) = if row_band { (0, 2, 2, 1) } else { (2, 0, 1, 2) };
        let change: fn(Position) -> super::TableChange =
            if row_band { RemoveRow } else { RemoveColumn };
        let mut table = Table::new(4, 4).unwrap();
        table.merge_cells(0, 0, 2, 2).unwrap();
        table.merge_cells(row, col, height, width).unwrap();
        for (r, c, t) in [(0, 0, "A"), (row, col, "B"), (3, 3, "Keep")] {
            table.set_cell_text(r, c, t).unwrap();
        }
        let original = deck(table);
        for at in [0, 1] {
            let changed = apply(&original, change(Position::new(at)));
            let view = changed.presentation().unwrap();
            let slide = view.slide_at(0).unwrap().unwrap();
            let grid = slide.shapes().unwrap()[1].as_table().unwrap();
            assert_eq!(grid.cell(0, 0), Some(if at == 0 { "" } else { "A" }));
            assert_eq!(grid.cell(row, col), Some(if at == 0 { "" } else { "B" }));
            assert_eq!(grid.cell(grid.rows() - 1, grid.columns() - 1), Some("Keep"));
        }
    }
}

#[test]
fn a_released_anchor_loses_its_fill_and_outer_dividers() {
    use litchi_ppt::odraw::{Kind, prop::Id};
    use litchi_ppt::writer::table::{CellBorder, CellBorderSide};
    let mut table = Table::new(3, 3).unwrap();
    table.merge_cells(0, 0, 2, 2).unwrap();
    table.set_cell_fill_rgb(0, 0, 0xff).unwrap();
    table.set_cell_fill_rgb(2, 2, 0x123456).unwrap();
    let edge = CellBorder {
        color: 0x184ca0,
        width_pt: 2,
    };
    for side in [CellBorderSide::Top, CellBorderSide::Left] {
        table.set_cell_border(0, 0, side, edge).unwrap();
    }
    table
        .set_cell_border(2, 2, CellBorderSide::Right, edge)
        .unwrap();
    let original = deck(table);
    for change in [RemoveRow, RemoveColumn] {
        let changed = apply(&original, change(Position::new(0)));
        let view = changed.presentation().unwrap();
        let slide = view.slide_at(0).unwrap().unwrap();
        let drawing = slide.officeart_drawing().unwrap().unwrap();
        let cells = drawing
            .shapes()
            .iter()
            .find(|s| s.kind() == Kind::Table)
            .unwrap()
            .children();
        assert_eq!(cells[0].props().get_int(Id::FillColor), None);
        assert!(
            cells
                .iter()
                .any(|c| c.props().get_int(Id::FillColor) == Some(0x123456))
        );
        assert_eq!(
            cells
                .iter()
                .filter(|s| s.props().get_int(Id::LineColor) == Some(0x184ca0))
                .count(),
            1
        );
    }
}

#[test]
fn inserted_cells_inherit_the_final_paragraph_mark() {
    use litchi_ppt::writer::{Paragraph, TextRun};
    let mut table = Table::new(4, 4).unwrap();
    table.merge_cells(0, 0, 2, 2).unwrap();
    for (r, c) in [(1, 2), (2, 1)] {
        table
            .set_cell_paragraphs(
                r,
                c,
                vec![
                    Paragraph::new("First"),
                    Paragraph::with_runs(vec![
                        TextRun::new("plain "),
                        TextRun::new("Style")
                            .bold()
                            .italic()
                            .size(22)
                            .color_rgb(190, 20, 70),
                    ])
                    .center(),
                ],
            )
            .unwrap();
    }
    let original = deck(table);
    for (row, seed) in [(true, ""), (true, "Style"), (true, "🌱"), (false, "")] {
        let mut edit = original.edit().unwrap();
        let p = Position::new;
        let target = super::Target::new(p(0), p(1));
        if row {
            edit.insert_table_row(target, p(1), None, &["", "", seed])
                .unwrap();
        } else {
            edit.insert_table_column(target, p(1), None, seed).unwrap();
        }
        let saved = edit.commit().unwrap().into_package();
        let view = saved.presentation().unwrap();
        let slide = view.slide_at(0).unwrap().unwrap();
        let grid = slide.shapes().unwrap()[1].as_table().unwrap();
        let runs = |n| {
            let (r, c) = if row { (n, 2) } else { (2, n) };
            slide
                .shape_text_runs(grid.cell_shape_id(r, c).unwrap())
                .unwrap()
                .unwrap()
        };
        let template = runs(2);
        assert_eq!(template.text(), "First\rplain Style");
        let inserted = runs(1);
        assert_eq!(inserted.text(), seed);
        assert_eq!(
            inserted.runs()[0].format,
            template.runs().last().unwrap().format
        );
        assert_eq!(
            inserted.paragraph_style_at(0),
            template.paragraph_style_at(template.text().len())
        );
    }
}

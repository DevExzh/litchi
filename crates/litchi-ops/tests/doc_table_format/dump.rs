//! Replay of table content and the properties of an inline row.
use super::{open_bytes, read};
use litchi_core::FileFormat;
use litchi_doc::parts::tap::{
    TableHorizontalAnchor, TableHorizontalPosition, TablePositioning, TableVerticalAnchor,
};
use litchi_doc::writer::{
    ListFormatOverride, ListLevel, ListStructure, NumberFormat, StyleDefinition,
    tap::{TableCell, TableRow},
};
use litchi_doc::{Builder, CharacterFormatting as Ch, ParagraphFormatting as Pa, StyleKind};
use litchi_ops::{BatchMode, File, create};

fn source(pa: Pa, runs: Vec<(&str, Ch)>, row: TableRow) -> File {
    let mut b = Builder::new();
    b.add_style(StyleDefinition::new(StyleKind::Paragraph, "Caption Text"))
        .unwrap();
    if pa.ilfo.is_some() {
        let mut def = ListStructure::new(1);
        let mut level = ListLevel::new(1, NumberFormat::Arabic);
        level.number_text = "%1.".into();
        def.add_level(level);
        b.add_list(def);
        b.add_list_override(ListFormatOverride::new(1, 1));
    }
    let t = b.add_table_in_flow(1, 2).unwrap();
    b.set_table_cell_paragraph_runs(
        t,
        0,
        0,
        runs.into_iter().map(|(s, c)| (s.into(), c)).collect(),
        pa,
    )
    .unwrap();
    b.set_table_cell_text(t, 0, 1, "Other").unwrap();
    b.set_table_row_formatting(
        t,
        0,
        TableRow {
            cells: vec![TableCell::default(); 2],
            ..row
        },
    )
    .unwrap();
    open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap()
}
fn warnings(file: &File) -> String {
    file.dump()
        .unwrap()
        .warnings()
        .iter()
        .map(|w| w.message())
        .filter(|s| s.contains("DOC table"))
        .collect::<Vec<_>>()
        .join(" ")
}
fn plain(pa: Pa, row: TableRow) -> File {
    source(pa, vec![("Cell", Ch::default())], row)
}
#[test]
fn plain_table_does_not_need_a_warning() {
    assert_eq!(warnings(&plain(Pa::default(), TableRow::default())), "");
}
#[test]
fn cell_paragraph_layout_is_named() {
    let file = plain(
        Pa {
            alignment: Some(2),
            space_after: Some(240),
            ..Default::default()
        },
        TableRow::default(),
    );
    assert!(warnings(&file).contains("paragraph formatting"));
}
#[test]
fn cell_paragraph_style_is_named() {
    let file = plain(
        Pa {
            style_index: Some(15),
            ..Default::default()
        },
        TableRow::default(),
    );
    assert!(warnings(&file).contains("style"));
}
#[test]
fn cell_list_is_named() {
    let file = plain(
        Pa {
            ilvl: Some(0),
            ilfo: Some(1),
            ..Default::default()
        },
        TableRow::default(),
    );
    assert!(warnings(&file).contains("list"));
}
#[test]
fn row_keep_with_next_is_not_silent() {
    assert!(
        warnings(&plain(
            Pa::default(),
            TableRow {
                keep_with_next: true,
                ..Default::default()
            }
        ))
        .contains("row")
    );
}
#[test]
fn floating_table_is_not_replayed_inline() {
    let file = plain(
        Pa::default(),
        TableRow {
            positioning: Some(TablePositioning {
                horizontal_anchor: TableHorizontalAnchor::Page,
                vertical_anchor: TableVerticalAnchor::Page,
            }),
            horizontal_position: TableHorizontalPosition::Offset(1200),
            ..Default::default()
        },
    );
    assert!(warnings(&file).contains("position"));
    assert!(
        !file
            .dump()
            .unwrap()
            .items()
            .iter()
            .any(|i| i.kind.as_deref() == Some("table"))
    );
}
#[test]
fn mixed_runs_warn_instead_of_formatting_the_whole_cell() {
    let file = source(
        Pa::default(),
        vec![
            (
                "Bold",
                Ch {
                    bold: Some(true),
                    ..Default::default()
                },
            ),
            ("plain", Ch::default()),
        ],
        TableRow::default(),
    );
    assert!(warnings(&file).contains("character formatting"));
}
#[test]
fn cell_font_size_color_and_bold_survive_replay() {
    let file = source(
        Pa::default(),
        vec![(
            "Cell",
            Ch {
                bold: Some(true),
                font_name: Some("Arial".into()),
                font_size: Some(40),
                color: Some((255, 0, 0)),
                ..Default::default()
            },
        )],
        TableRow::default(),
    );
    let dump = file.dump().unwrap();
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let restored = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap()
            .into_file();
        let path = "/body/tbl[1]/tr[1]/tc[1]";
        for (name, value) in [
            ("bold", "true"),
            ("color", "#FF0000"),
            ("size", "20pt"),
            ("font", "Arial"),
        ] {
            assert_eq!(
                read(&restored, path, name).as_deref(),
                Some(value),
                "{name}"
            );
            assert_eq!(
                read(&restored, super::CELL, name),
                read(&file, super::CELL, name)
            );
        }
    }
}
#[test]
fn word_recomputed_grid_keeps_the_percent_and_the_inline_tables() {
    let file = open_bytes(
        include_bytes!("../../../../test-data/word/tables/position-and-width.doc").to_vec(),
    )
    .unwrap();
    assert!(warnings(&file).contains("position"));
    let dump = file.dump().unwrap();
    assert_eq!(
        dump.items()
            .iter()
            .filter(|i| i.kind.as_deref() == Some("table"))
            .count(),
        2
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let back = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        assert_eq!(
            read(back.file(), "/body/tbl[2]", "width").as_deref(),
            Some("50%")
        );
        assert_eq!(
            read(back.file(), "/body/tbl[1]/tr[1]/tc[1]", "bold").as_deref(),
            Some("true")
        );
    }
}

#[test]
fn tables_in_a_formatted_body_survive_a_conservative_history_estimate() {
    let mut b = Builder::new();
    for i in 0..50 {
        let t = b.add_table_in_flow(3, 3).unwrap();
        b.set_table_cell_text(t, 0, 0, &format!("Item {i}"))
            .unwrap();
        for _ in 0..2 {
            b.add_paragraph_runs(
                vec![(
                    "After".into(),
                    Ch {
                        bold: Some(true),
                        ..Default::default()
                    },
                )],
                Pa::default(),
            )
            .unwrap();
        }
    }
    let file = open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap();
    let dump = file.dump().unwrap();
    assert!(
        dump.items()
            .iter()
            .any(|item| item.kind.as_deref() == Some("table"))
    );
}

#[test]
fn cleared_cell_lines_stay_off_over_direct_and_styled_borders() {
    use litchi_ops::Props;
    let mut b = Builder::new();
    let mut style = StyleDefinition::new(StyleKind::Table, "Boxed");
    style.property_sets[0] = vec![0x13, 0xd6, 48];
    for _ in 0..6 {
        style.property_sets[0].extend([255, 0, 0, 0, 8, 1, 0, 0]);
    }
    b.add_style(style).unwrap();
    b.add_table(2, 2).unwrap();
    let file = open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap();
    let table = "/body/tbl[1]";
    for setting in [("border.all", "single;8;FF0000"), ("style", "Boxed")] {
        let lined = file.set(table, Props::from_wire([setting])).unwrap();
        for (mask, key) in [
            (1, "border.top"),
            (2, "border.left"),
            (4, "border.bottom"),
            (8, "border.right"),
            (15, "border.all"),
        ] {
            for token in ["nil", "none"] {
                let source = lined
                    .set(super::CELL, Props::from_wire([(key, token)]))
                    .unwrap();
                let dump = source.dump().unwrap();
                for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
                    let back = create(FileFormat::Doc)
                        .unwrap()
                        .batch(dump.items(), mode)
                        .unwrap();
                    let package =
                        litchi_doc::Package::from_bytes(&back.file().to_bytes().unwrap()).unwrap();
                    let rows = package.document().tables().unwrap()[0].rows().unwrap();
                    let cells = rows[0].cells().unwrap();
                    let d = cells[1].properties().unwrap().direct_style;
                    assert_eq!(
                        [d.border_top, d.border_left, d.border_bottom, d.border_right],
                        [1, 2, 4, 8].map(|side| mask & side != 0),
                        "{setting:?} {key} {token}"
                    );
                    assert!(rows[0].properties().unwrap().border_right.is_some());
                    assert!(!cells[0].properties().unwrap().direct_style.border_right);
                }
            }
        }
    }
}

#[test]
fn cleared_shading_and_diagonals_are_named_when_the_table_cannot_supply_them() {
    use litchi_doc::parts::tap::{BorderStyle, BorderType, CellBorders, CellShading};
    use litchi_ops::Props;
    let line = Some(BorderStyle {
        border_type: BorderType::Single,
        width: 8,
        color: None,
        spacing: 0,
        shadow: false,
        frame: false,
    });
    let mut b = Builder::new();
    let t = b.add_table(1, 2).unwrap();
    b.set_table_row_formatting(
        t,
        0,
        TableRow {
            cells: vec![
                TableCell {
                    shading: Some(CellShading::default()),
                    borders: CellBorders {
                        diagonal_down: line,
                        diagonal_up: line,
                        ..Default::default()
                    },
                    ..Default::default()
                };
                2
            ],
            ..Default::default()
        },
    )
    .unwrap();
    let file = open_bytes(b.build().unwrap().to_bytes().unwrap()).unwrap();
    let file = file
        .set(
            super::CELL,
            Props::from_wire([("border.tl2br", "nil"), ("border.tr2bl", "none")]),
        )
        .unwrap();
    let report = warnings(&file);
    for group in ["cell shading", "border.tl2br", "border.tr2bl"] {
        assert!(report.contains(group), "{group}: {report}");
    }
}

#[test]
fn wide_rows_keep_every_fully_cleared_cell() {
    use litchi_ops::Props;

    let source = open_bytes(super::document(9)).unwrap();
    let mut file = source
        .set(
            "/body/tbl[1]",
            Props::from_wire([("border.all", "single;8;FF0000")]),
        )
        .unwrap();
    for r in 1..=2 {
        for c in 1..=9 {
            file = file
                .set(
                    format!("/body/tbl[1]/tr[{r}]/tc[{c}]").as_str(),
                    Props::from_wire([("border.all", "nil")]),
                )
                .unwrap();
        }
    }
    let dump = file.dump().unwrap();
    let items = serde_json::to_string(dump.items()).unwrap();
    assert_eq!(
        items.matches("\"border.all\":\"none\"").count(),
        18,
        "{items}"
    );
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let result = create(FileFormat::Doc)
            .unwrap()
            .batch(dump.items(), mode)
            .unwrap();
        let package = litchi_doc::Package::from_bytes(&result.file().to_bytes().unwrap()).unwrap();
        for row in package.document().tables().unwrap()[0].iter_rows() {
            for cell in row.cells().unwrap() {
                let sides = cell.properties().unwrap().direct_style;
                assert!(
                    sides.border_left
                        && sides.border_right
                        && sides.border_top
                        && sides.border_bottom
                );
            }
        }
    }
}

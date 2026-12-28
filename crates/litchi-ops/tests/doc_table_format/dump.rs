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

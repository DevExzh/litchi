use super::*;
use crate::{BorderStyle, Color, FillPattern, HorizontalAlignment, VerticalAlignment};

fn fixture() -> Vec<u8> {
    let mut builder = crate::Builder::new();
    let data = builder.add_worksheet("Data").unwrap();
    builder.write_number(data, 0, 0, 1.0).unwrap();
    builder.write_number(data, 0, 1, 2.0).unwrap();
    builder.write_string(data, 1, 0, "text").unwrap();
    builder.build().unwrap().to_bytes().unwrap()
}

fn reader(snapshot: &Snapshot) -> Reader<Cursor<Vec<u8>>> {
    Reader::new(Cursor::new(snapshot.bytes().to_vec())).unwrap()
}

#[test]
fn alignment_border_and_fill_changes_author_one_shared_xf() {
    let bytes = fixture();
    let source = Snapshot::from_bytes(bytes.clone(), Limits::default()).unwrap();
    let xf_count = source.inner.xf_records.len();
    let change = FormatChange {
        locked: Some(false),
        formula_hidden: Some(true),
        horizontal: Some(HorizontalAlignment::Center),
        vertical: Some(VerticalAlignment::Top),
        wrap_text: Some(true),
        indent: Some(2),
        text_rotation: Some(180),
        reading_order: Some(crate::ReadingOrder::RightToLeft),
        border_diagonal: Some(BorderStyle::Dotted),
        diagonal_up: Some(true),
        border_color: Some(Some(Color::new(255, 0, 0))),
        border_all: Some(BorderStyle::Medium),
        border_bottom: Some(BorderStyle::Thin),
        border_left: Some(BorderStyle::Double),
        fill_pattern: Some(FillPattern::Solid),
        fill_foreground: Some(Color::new(0xff, 0x00, 0x00)),
        ..FormatChange::default()
    };
    let mut edit = source.edit();
    edit.set_cell_format(
        Selector::Position(Position::new(0)),
        Reference::new(0, 0).unwrap(),
        &change,
    )
    .unwrap();
    edit.set_cell_format(
        Selector::Position(Position::new(0)),
        Reference::new(0, 1).unwrap(),
        &change,
    )
    .unwrap();
    // An absent coordinate gains a formatting-only blank cell.
    edit.set_cell_format(
        Selector::Position(Position::new(0)),
        Reference::new(5, 5).unwrap(),
        &change,
    )
    .unwrap();
    let (target, patch) = edit.commit().unwrap().into_parts();
    assert_eq!(target.inner.xf_records.len(), xf_count + 1);
    let reader = reader(&target);
    let worksheet = reader.xls_worksheet(0).unwrap();
    for (row, column) in [(0, 0), (0, 1), (5, 5)] {
        let format = worksheet.format_for_cell(row, column).unwrap();
        assert_eq!(format.alignment().horizontal(), HorizontalAlignment::Center);
        assert_eq!(format.alignment().vertical(), VerticalAlignment::Top);
        assert!(!format.locked());
        assert!(format.hidden());
        assert!(format.alignment().wraps_text());
        assert_eq!(format.alignment().indent(), 2);
        assert_eq!(
            format.alignment().rotation(),
            crate::TextRotation::Clockwise(90)
        );
        assert_eq!(
            format.alignment().reading_order(),
            crate::ReadingOrder::RightToLeft
        );
        assert!(format.borders().diagonal_up() && !format.borders().diagonal_down());
        assert_eq!(format.borders().diagonal().style(), BorderStyle::Dotted);
        assert_eq!(format.borders().diagonal().color_index(), 64);
        assert_eq!(format.borders().top().style(), BorderStyle::Medium);
        assert_eq!(format.borders().right().color_index(), 10);
        assert_eq!(format.borders().bottom().style(), BorderStyle::Thin);
        assert_eq!(format.borders().left().style(), BorderStyle::Double);
        assert_eq!(format.fill().pattern(), FillPattern::Solid);
        assert_eq!(
            format.fill().foreground_color(reader.palette()),
            Some(Color::new(0xff, 0x00, 0x00))
        );
    }
    assert!(matches!(
        worksheet.get_cell(5, 5).map(|cell| cell.value().clone()),
        Some(CellValue::Empty)
    ));
    // The untouched cell keeps its original XF.
    assert_eq!(
        target
            .worksheet(Selector::Position(Position::new(0)))
            .unwrap()
            .unwrap()
            .cell(Reference::new(1, 0).unwrap())
            .unwrap()
            .unwrap()
            .style(),
        source
            .worksheet(Selector::Position(Position::new(0)))
            .unwrap()
            .unwrap()
            .cell(Reference::new(1, 0).unwrap())
            .unwrap()
            .unwrap()
            .style()
    );
    assert_eq!(patch.inverse().apply(&target).unwrap().bytes(), &bytes[..]);
    let replayed = patch.semantic().apply(&source).unwrap().into_parts().0;
    assert_eq!(replayed.bytes(), target.bytes());
}

#[test]
fn ineffective_and_invalid_format_changes() {
    let source = Snapshot::from_bytes(fixture(), Limits::default()).unwrap();
    let mut edit = source.edit();
    edit.set_cell_format(
        Selector::Position(Position::new(0)),
        Reference::new(0, 0).unwrap(),
        &FormatChange::default(),
    )
    .unwrap();
    let current = {
        let reader = reader(&source);
        reader
            .xls_worksheet(0)
            .unwrap()
            .format_for_cell(0, 0)
            .unwrap()
            .alignment()
            .horizontal()
    };
    let same = FormatChange {
        horizontal: Some(current),
        ..FormatChange::default()
    };
    edit.set_cell_format(
        Selector::Position(Position::new(0)),
        Reference::new(0, 0).unwrap(),
        &same,
    )
    .unwrap();
    let commit = edit.commit().unwrap();
    assert!(!commit.diagnostics().changed());

    let mut edit = source.edit();
    let change = FormatChange {
        indent: Some(16),
        ..FormatChange::default()
    };
    assert!(
        edit.set_cell_format(
            Selector::Position(Position::new(0)),
            Reference::new(0, 0).unwrap(),
            &change
        )
        .is_err()
    );
    let change = FormatChange {
        fill_foreground: Some(Color::new(0x12, 0x34, 0x56)),
        ..FormatChange::default()
    };
    assert!(matches!(
        edit.set_cell_format(
            Selector::Position(Position::new(0)),
            Reference::new(0, 0).unwrap(),
            &change
        ),
        Err(Error::UnsupportedFeature(_))
    ));
    assert!(edit.structural_changes.is_empty() && edit.resource_changes.is_empty());
}

#[test]
fn setting_one_protection_flag_preserves_the_other_inherited_flag() {
    let mut cell = [0_u8; 20];
    // Cell XF with parent 3 and local protection disabled.
    cell[4] = 0x32;
    let change = FormatChange {
        locked: Some(true),
        ..FormatChange::default()
    };
    let (changed, _) = format::apply(&cell, &change, &crate::Palette::default(), None, |index| {
        assert_eq!(index, 3);
        Some(2)
    })
    .unwrap();
    assert_eq!(changed[4], 0x33);
    assert_eq!(changed[9], 0x80);
    let (unchanged, _) = format::apply(&changed, &change, &crate::Palette::default(), None, |_| {
        Some(0)
    })
    .unwrap();
    assert_eq!(unchanged, changed);
    // An extension cannot be copied into a newly authored XF.
    cell[17] = 2;
    assert!(matches!(
        format::apply(&cell, &change, &crate::Palette::default(), None, |_| Some(
            0
        )),
        Err(Error::UnsupportedFeature(_))
    ));
}

#[test]
fn overlapping_format_edit_is_refused_before_comparing_with_original_style() {
    let bytes = include_bytes!("../../../../test-data/ole/xls/Simple.xls");
    let source = Snapshot::from_bytes(bytes.to_vec(), Limits::default()).unwrap();
    let target = Reference::new(0, 0).unwrap();
    let sheet = Selector::Position(Position::new(0));
    let mut edit = source.edit();
    edit.set_cell_format(
        sheet,
        target,
        &FormatChange {
            locked: Some(false),
            ..FormatChange::default()
        },
    )
    .unwrap();
    let second = edit.set_cell_format(
        sheet,
        target,
        &FormatChange {
            locked: Some(true),
            ..FormatChange::default()
        },
    );
    assert!(matches!(second, Err(Error::Refused(_))));
    let (committed, _) = edit.commit().unwrap().into_parts();
    assert!(
        !reader(&committed)
            .xls_worksheet(0)
            .unwrap()
            .format_for_cell(0, 0)
            .unwrap()
            .locked()
    );
}

#[test]
fn absent_cell_keeps_column_xf_when_setting_protection() {
    use crate::writer::book::{Book, ColumnInfo, RowInfo, Sheet, Styles, Xf, write};
    let mut sheet = Sheet::new("Data");
    let mut styles = Styles::default();
    styles.cell_xfs[0].locked = false;
    styles.cell_xfs.push(Xf {
        locked: true,
        number_format: 2,
        ..Default::default()
    });
    styles.cell_xfs.push(Xf {
        locked: false,
        number_format: 3,
        ..Default::default()
    });
    sheet.rows.insert(
        5,
        RowInfo {
            xf: Some(2),
            ..Default::default()
        },
    );
    sheet.columns.push(ColumnInfo {
        first: 1,
        last: 1,
        xf: Some(1),
        width: Some(12.0),
        hidden: false,
        outline: 0,
        collapsed: false,
    });
    let input = write(&Book {
        sheets: vec![sheet],
        styles,
        ..Default::default()
    })
    .unwrap()
    .package
    .to_bytes()
    .unwrap();
    let book = crate::Package::from_bytes(&input).unwrap();
    for (row, change, format_id, locked, hidden) in [
        (
            4,
            FormatChange {
                formula_hidden: Some(true),
                ..Default::default()
            },
            2,
            true,
            true,
        ),
        (
            4,
            FormatChange {
                locked: Some(false),
                ..Default::default()
            },
            2,
            false,
            false,
        ),
        (
            5,
            FormatChange {
                formula_hidden: Some(true),
                ..Default::default()
            },
            3,
            false,
            true,
        ),
    ] {
        let mut edit = book.edit().unwrap();
        edit.set_cell_format("Data", Reference::new(row, 1).unwrap(), &change)
            .unwrap();
        let out = edit.commit().unwrap().into_package().to_bytes().unwrap();
        let reopened = crate::Package::from_bytes(&out).unwrap();
        let xf = reopened
            .reader_ref()
            .unwrap()
            .xls_worksheet(0)
            .unwrap()
            .format_for_cell(row, 1)
            .unwrap();
        assert_eq!(
            (xf.number_format_id(), xf.locked(), xf.hidden()),
            (format_id, locked, hidden)
        );
    }
}

#[test]
fn missing_style_parent_refuses_an_apparent_protection_noop() {
    let mut xf = [0; 20];
    xf[4..6].copy_from_slice(&(800_u16 << 4 | 2).to_le_bytes());
    let change = FormatChange {
        locked: Some(false),
        ..FormatChange::default()
    };
    for apply_protection in [0, 0x80] {
        xf[9] = apply_protection;
        assert!(matches!(
            format::apply(&xf, &change, &crate::Palette::default(), None, |_| None),
            Err(Error::UnsupportedFeature(_))
        ));
    }
}

#[test]
fn absent_cell_protection_resolves_normal_row_column_and_cell_xfs() {
    use crate::writer::book::{Book, Cell, ColumnInfo, RowInfo, Sheet, Styles, Value, Xf, write};
    for bits in 0u8..4 {
        let mut styles = Styles::default();
        let xf = |n: u8| Xf {
            locked: n & 1 != 0,
            hidden: n & 2 != 0,
            ..Xf::default()
        };
        styles.style_xfs[0] = xf(bits);
        styles.cell_xfs = vec![xf(bits ^ 3), xf(bits ^ 1), xf(bits ^ 2)];
        let mut sheet = Sheet::new("Data");
        sheet.rows.insert(
            2,
            RowInfo {
                xf: Some(1),
                ..RowInfo::default()
            },
        );
        sheet.columns.push(ColumnInfo {
            first: 1,
            last: 1,
            xf: Some(2),
            width: None,
            hidden: false,
            outline: 0,
            collapsed: false,
        });
        sheet.cells.push(Cell {
            row: 2,
            column: 3,
            xf: 0,
            value: Value::Number(3.0),
            formula: None,
        });
        let book = write(&Book {
            styles,
            sheets: vec![sheet],
            ..Book::default()
        })
        .unwrap()
        .package;
        for (row, col, effective) in [
            (0, 2, bits),
            (0, 1, bits ^ 2),
            (2, 1, bits ^ 1),
            (2, 3, bits ^ 3),
        ] {
            for (mask, unchanged) in [(1, true), (2, true), (1, false), (2, false)] {
                let expected = if unchanged {
                    effective
                } else {
                    effective ^ mask
                };
                let change = FormatChange {
                    locked: (mask == 1).then_some(expected & 1 != 0),
                    formula_hidden: (mask == 2).then_some(expected & 2 != 0),
                    ..Default::default()
                };
                let mut edit = book.edit().unwrap();
                edit.set_cell_format("Data", Reference::new(row, col).unwrap(), &change)
                    .unwrap();
                let committed = edit.commit().unwrap();
                assert_eq!(
                    committed.diagnostics().changed(),
                    !unchanged,
                    "Normal={bits}, {row}/{col}"
                );
                if !unchanged {
                    let package = committed.into_package();
                    let format = package
                        .reader_ref()
                        .unwrap()
                        .xls_worksheet(0)
                        .unwrap()
                        .format_for_cell(row, col)
                        .unwrap();
                    assert_eq!(
                        (format.locked(), format.hidden()),
                        (expected & 1 != 0, expected & 2 != 0)
                    );
                }
            }
        }
    }
}

#[test]
fn fill_keeps_the_cells_theme_extension_and_replays_it() {
    let bytes =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xls");
    let source = Snapshot::from_bytes(bytes.to_vec(), Limits::default()).unwrap();
    let original = reader(&source);
    let extensions = original.formatting().xf_extensions();
    let base = extensions.iter().find(|ext| ext.xf_index() == 15).unwrap();
    let mut edit = source.edit();
    for column in [2, 3] {
        edit.set_cell_format(
            Selector::Position(Position::new(0)),
            Reference::new(2, column).unwrap(),
            &FormatChange {
                fill_pattern: Some(FillPattern::Solid),
                fill_foreground: Some(Color::new(255, 0, 0)),
                text_rotation: Some(45),
                border_all: Some(BorderStyle::Thick),
                ..Default::default()
            },
        )
        .unwrap();
    }
    let (target, patch) = edit.commit().unwrap().into_parts();
    let reopened = reader(&target);
    let (new, old) = reopened.formatting().xf_extensions().split_last().unwrap();
    assert_eq!(old, extensions);
    assert_eq!(new.properties(), base.properties());
    for column in [2, 3] {
        let xf = reopened
            .xls_worksheet(0)
            .unwrap()
            .format_for_cell(2, column)
            .unwrap();
        assert_eq!(xf.index(), new.xf_index());
        assert!(xf.has_xf_extension());
        assert_eq!(
            xf.alignment().rotation(),
            crate::TextRotation::CounterClockwise(45)
        );
        assert_eq!(xf.borders().left().style(), BorderStyle::Thick);
        assert_eq!(
            xf.fill().foreground_color(reopened.palette()),
            Some(Color::new(255, 0, 0))
        );
    }
    let json = patch.semantic().to_deterministic_json().unwrap();
    let semantic = SemanticPatch::from_deterministic_json(&json).unwrap();
    let replay = semantic.apply(&source).unwrap().into_parts().0;
    assert_eq!(replay.bytes(), target.bytes());
    let restored = semantic.inverse().apply(&target).unwrap().into_parts().0;
    assert_eq!(reader(&restored).formatting().xf_extensions(), extensions);
    assert_eq!(patch.inverse().apply(&target).unwrap().bytes(), bytes);
}

#[test]
fn explicit_fill_overrides_only_the_matching_theme_property() {
    use crate::{ExtProp, FullColorExt, FullColorType, XfExt};
    let theme = FullColorExt::try_new(FullColorType::Theme, 0, 1).unwrap();
    let source = XfExt::try_new(
        15,
        vec![
            ExtProp::FillForegroundColor(theme),
            ExtProp::FillBackgroundColor(theme),
            ExtProp::BorderTopColor(theme),
        ],
    )
    .unwrap();
    let change = FormatChange {
        fill_foreground: Some(Color::new(255, 0, 0)),
        ..Default::default()
    };
    let mut target = [0; 20];
    let kept = format::retained_properties(Some(&source), &change, &mut target);
    assert_eq!(kept, &source.properties()[1..]);
    let change = FormatChange {
        border_color: Some(None),
        ..Default::default()
    };
    target[9] = 0;
    let kept = format::retained_properties(Some(&source), &change, &mut target);
    assert_eq!(kept, &source.properties()[..2]);
    assert_eq!(target[9], 0x20);
}

#[test]
fn equal_border_colors_keep_the_original_index() {
    for index in [0_u32, 2, 39] {
        let palette = crate::Palette::default();
        let mut xf = [0_u8; 20];
        xf[10..14].copy_from_slice(&(1 | index << 16).to_le_bytes());
        let mut change = FormatChange {
            border_left: Some(BorderStyle::Thin),
            ..Default::default()
        };
        change.border_colors[0] = Some(palette.color(index as u16));
        let (same, _) = format::apply(&xf, &change, &palette, None, |_| None).unwrap();
        assert_eq!(same, xf);
    }
}

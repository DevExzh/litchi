//! Worksheet insertions preserve the closing identifier and unrelated future records.

use litchi_opc::PackURI;
use litchi_xlsb::Package;
use litchi_xlsb::builder::{Image, ImageFormat, chart::Anchor};
use litchi_xlsb::merged_cells::MergedCell;
use litchi_xlsb::raw::{Encoder, Kind, Limits, Records, kind};
use litchi_xlsb::scenarios::{ChangedCell, Manager, Scenario};
use litchi_xlsb::{slicer, sparkline, timeline};

fn sheet(package: &Package) -> &[u8] {
    package
        .opc_package()
        .get_part(&PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap()
        .blob()
}

fn check_insert(first: Kind, last: Kind, edit: impl Fn(&Package) -> Package) {
    let uri = PackURI::new("/xl/worksheets/sheet1.bin").unwrap();
    for (uid, future) in [(false, false), (true, false), (true, true)] {
        let source = Package::new().unwrap();
        let data = sheet(&source);
        let offset = Records::new(data, Limits::DEFAULT)
            .map(Result::unwrap)
            .find(|r| r.kind() == kind::END_SHEET)
            .unwrap()
            .offset();
        let mut bytes = data[..offset].to_vec();
        let mut out = Encoder::new(&mut bytes, Limits::DEFAULT);
        if future {
            out.write_record(kind::FRT_BEGIN, &[2, 14, 1, 0]).unwrap();
            out.write_record(Kind::new(0x1234).unwrap(), b"preserve")
                .unwrap();
            out.write_record(kind::FRT_END, &[]).unwrap();
        }
        if uid {
            out.write_record(kind::AC_BEGIN, &[1, 0, 0, 16, 0, 128])
                .unwrap();
            out.write_record(Kind::new(3072).unwrap(), &[42; 16])
                .unwrap();
            out.write_record(kind::AC_END, &[]).unwrap();
        }
        bytes.extend_from_slice(&data[offset..]);
        let mut opc = source.into_opc();
        opc.get_part_mut(&uri).unwrap().set_blob(bytes);
        let before = Package::from_opc(opc).unwrap();
        let after = edit(&before);
        let original = sheet(&before);
        let updated = sheet(&after);
        let end = updated.len() - (original.len() - offset);
        assert_eq!(&updated[..offset], &original[..offset]);
        assert_eq!(&updated[end..], &original[offset..]);
        let kinds: Vec<_> = Records::new(&updated[offset..end], Limits::DEFAULT)
            .map(|r| r.unwrap().kind())
            .collect();
        if matches!(
            first,
            kind::BEGIN_SPARKLINE_GROUPS | kind::BEGIN_SLICERS_EX | kind::BEGIN_TIMELINES_EX
        ) {
            assert_eq!(kinds[..2], [kind::FRT_BEGIN, first]);
            assert_eq!(kinds[kinds.len() - 2..], [last, kind::FRT_END]);
        } else {
            assert_eq!(kinds.first(), Some(&first));
            assert_eq!(kinds.last(), Some(&last));
        }
    }
}

#[test]
fn watches_and_phonetic_defaults() {
    use litchi_xlsb::cell_watches::{Alignment, Info, Type, Watch};

    check_insert(kind::PHONETIC_INFO, kind::END_CELL_WATCHES, |source| {
        let mut edit = source.edit_cell_watches().unwrap();
        edit.add(0, Watch::new(2, 3).unwrap()).unwrap();
        edit.set_phonetic(0, Info::new(0, Type::Hiragana, Alignment::Center))
            .unwrap();
        edit.commit().unwrap().into_package()
    });
}

#[test]
fn both_merge_writers() {
    let range = MergedCell::new(0, 1, 0, 1);
    check_insert(kind::BEGIN_MERGE_CELLS, kind::END_MERGE_CELLS, |source| {
        let mut edit = source.edit().unwrap();
        edit.merge_cells(0, range.clone()).unwrap();
        edit.commit().unwrap().into_package()
    });
    check_insert(kind::BEGIN_MERGE_CELLS, kind::END_MERGE_CELLS, |source| {
        let mut edit = source.edit_merged_cells().unwrap();
        edit.add_merged_cell_range(0, range.clone()).unwrap();
        edit.commit().unwrap().into_package()
    });
}

#[test]
fn scenarios() {
    check_insert(kind::BEGIN_SCEN_MAN, kind::END_SCEN_MAN, |source| {
        let mut scenario = Scenario::new("Plan", "Analyst").unwrap();
        scenario
            .set_changed_cells(vec![ChangedCell::new(0, 0, "42").unwrap()])
            .unwrap();
        let mut edit = source.edit_scenarios().unwrap();
        edit.set_scenarios(0, &Manager::new(vec![scenario]).unwrap())
            .unwrap();
        edit.commit().unwrap().into_package()
    });
}

#[test]
fn image() {
    check_insert(kind::DRAWING, kind::DRAWING, |source| {
        let mut edit = source.edit().unwrap();
        let image = Image::new(
            include_bytes!("../../../test-data/equations/x-squared.png").to_vec(),
            ImageFormat::Png,
            Anchor::new(0, 3, 2, 7),
            &litchi_xlsb::package::drawing_image::Limits::DEFAULT,
        )
        .unwrap();
        edit.insert_image(0, image).unwrap();
        edit.commit().unwrap().into_package()
    });
}

#[test]
fn drawing_transfer() {
    let donor = Package::from_bytes(include_bytes!(
        "../../../test-data/poi/test-data/spreadsheet/testVarious.xlsb"
    ))
    .unwrap();
    check_insert(kind::DRAWING, kind::DRAWING, |source| {
        let mut edit = source.edit().unwrap();
        edit.transfer_drawing_object(donor.workbook().unwrap(), 0, 0, 0)
            .unwrap();
        edit.commit().unwrap().into_package()
    });
}

#[test]
fn sparklines() {
    use sparkline::{Color, Colors, Group, Groups, Limits, Location, Sparkline, SparklineType};
    check_insert(
        kind::BEGIN_SPARKLINE_GROUPS,
        kind::END_SPARKLINE_GROUPS,
        |source| {
            let mut edit = source.edit_sparklines().unwrap();
            let group = Group::new(
                SparklineType::Line,
                Colors::uniform(Color::rgb(20, 40, 60, 255, 0)),
                vec![Sparkline::new(Location::new(4, 7).unwrap(), None)],
                Limits::DEFAULT,
            )
            .unwrap();
            edit.set(0, Groups::new(vec![group], Limits::DEFAULT).unwrap())
                .unwrap();
            edit.commit().unwrap().into_package()
        },
    );
}

#[test]
fn slicers() {
    check_insert(kind::BEGIN_SLICERS_EX, kind::END_SLICERS_EX, |source| {
        let mut edit = source.edit_slicers().unwrap();
        let mut cache = slicer::Native::new(0);
        cache.items.push(slicer::Item {
            cache_index: 0,
            selected: true,
            no_data: false,
        });
        edit.upsert_cache(slicer::Cache::native("States", "State", cache))
            .unwrap();
        edit.upsert_view(0, slicer::View::new("StateView", "States"))
            .unwrap();
        let after = edit.commit().unwrap().into_package();
        let mut remove = after.edit_slicers().unwrap();
        remove.remove_views(0).unwrap();
        assert_eq!(sheet(remove.commit().unwrap().package()), sheet(source));
        after
    });
}

#[test]
fn removing_the_last_slicer_ignores_the_wrapper_version() {
    let mut opc = Package::from_bytes(include_bytes!(
        "../../../test-data/microsoft-office/excel/excel-pivot-controls.xlsb"
    ))
    .unwrap()
    .into_opc();
    let part = opc
        .get_part_mut(&PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap();
    let mut bytes = part.blob().to_vec();
    let start = Records::new(&bytes, Limits::DEFAULT)
        .map(Result::unwrap)
        .find(|r| r.kind() == kind::BEGIN_SLICERS_EX)
        .unwrap()
        .offset();
    bytes[start - 4..start].copy_from_slice(&[3, 15, 0, 0]);
    part.set_blob(bytes.clone());
    let before = Package::from_opc(opc).unwrap();
    let mut edit = before.edit_slicers().unwrap();
    edit.remove_views(1).unwrap();
    let (after, patch) = edit.commit().unwrap().into_parts();
    assert!(
        !Records::new(sheet(&after), Limits::DEFAULT)
            .any(|r| r.unwrap().kind() == kind::BEGIN_SLICERS_EX)
    );
    assert_eq!(
        sheet(after.apply_slicers(&patch.inverse()).unwrap().package()),
        bytes
    );
}

#[test]
fn timelines() {
    check_insert(kind::BEGIN_TIMELINES_EX, kind::END_TIMELINES_EX, |source| {
        let mut edit = source.edit_timelines().unwrap();
        let dates = timeline::Range::new("2024-01-01T00:00:00Z", "2024-12-31T23:59:59Z").unwrap();
        let state = timeline::State::new(dates, 0, timeline::FilterType::DateBetween);
        edit.upsert_cache(timeline::Cache::new("Dates", "Date", state))
            .unwrap();
        edit.upsert_view(
            0,
            timeline::View::new("Sales", "Dates", timeline::Level::Month),
        )
        .unwrap();
        let after = edit.commit().unwrap().into_package();
        let mut remove = after.edit_timelines().unwrap();
        remove.remove_views(0).unwrap();
        assert_eq!(sheet(remove.commit().unwrap().package()), sheet(source));
        after
    });
}

#[test]
fn merges_follow_custom_views_and_precede_tables() {
    for (input, boundary, before) in [
        (
            include_bytes!("../../../test-data/microsoft-office/excel/excel-date1904-breaks.xlsb")
                .as_slice(),
            kind::END_USER_SH_VIEWS,
            false,
        ),
        (
            include_bytes!("../../../test-data/unified-ops/acceptance-fixtures/table.xlsb")
                .as_slice(),
            kind::BEGIN_LIST_PARTS,
            true,
        ),
    ] {
        let package = Package::from_bytes(input).unwrap();
        let mut edit = package.edit_merged_cells().unwrap();
        edit.add_merged_cell_range(0, MergedCell::new(0, 1, 680, 681))
            .unwrap();
        let (after, patch) = edit.commit().unwrap().into_parts();
        let kinds: Vec<_> = Records::new(sheet(&after), Limits::DEFAULT)
            .map(|r| r.unwrap().kind())
            .collect();
        let at = |k| kinds.iter().position(|&v| v == k).unwrap();
        assert_eq!(at(kind::BEGIN_MERGE_CELLS) < at(boundary), before);
        let undo = after.apply_merged_cells(&patch.inverse()).unwrap();
        assert_eq!(undo.package().to_bytes().unwrap(), input);
    }
}

fn overlapping_columns() -> Package {
    let source = Package::new().unwrap();
    let data = sheet(&source);
    let at = Records::new(data, Limits::DEFAULT)
        .map(Result::unwrap)
        .find(|record| record.kind() == kind::BEGIN_SHEET_DATA)
        .unwrap()
        .offset();
    let mut bytes = data[..at].to_vec();
    let mut writer = Encoder::new(&mut bytes, Limits::DEFAULT);
    writer.write_record(kind::BEGIN_COL_INFOS, &[]).unwrap();
    for (first, last, width) in [(7u32, 7u32, 2304u32), (3, 3, 2048), (1, 5, 3072)] {
        let mut info = [0; 18];
        info[..4].copy_from_slice(&first.to_le_bytes());
        info[4..8].copy_from_slice(&last.to_le_bytes());
        info[8..12].copy_from_slice(&width.to_le_bytes());
        info[16] = 2;
        writer.write_record(kind::COL_INFO, &info).unwrap();
    }
    writer.write_record(kind::END_COL_INFOS, &[]).unwrap();
    bytes.extend_from_slice(&data[at..]);
    let mut opc = source.into_opc();
    opc.get_part_mut(&PackURI::new("/xl/worksheets/sheet1.bin").unwrap())
        .unwrap()
        .set_blob(bytes);
    Package::from_opc(opc).unwrap()
}

#[test]
fn editing_binary_columns_orders_unsorted_and_overlapping_spans() {
    use litchi_xlsb::sheet::settings::Layout;
    let book = overlapping_columns();
    let mut edit = book
        .edit_worksheet_settings_with_options(Default::default())
        .unwrap();
    let hide = Layout {
        hidden: Some(true),
        ..Default::default()
    };
    for index in [6, 2, 0] {
        edit.set_column_layout(
            0,
            litchi_sheet::Column::new(index).unwrap(),
            &hide,
            None,
            None,
        )
        .unwrap();
    }
    let updated = edit.commit().unwrap().into_package();
    let columns: Vec<_> = Records::new(sheet(&updated), Limits::DEFAULT)
        .map(Result::unwrap)
        .filter(|r| r.kind() == kind::COL_INFO)
        .map(|r| {
            let info = r.payload();
            let field = |i: usize| u32::from_le_bytes(info[i..i + 4].try_into().unwrap());
            (field(0), field(4), field(8), info[16])
        })
        .collect();
    assert_eq!(
        columns.iter().map(|v| (v.0, v.1)).collect::<Vec<_>>(),
        [(0, 0), (1, 1), (2, 2), (3, 3), (4, 5), (6, 6), (7, 7)]
    );
    assert_eq!(
        columns[1..5],
        [
            (1, 1, 3072, 2),
            (2, 2, 3072, 3),
            (3, 3, 2048, 2),
            (4, 5, 3072, 2)
        ]
    );
}

#[test]
fn grouped_widths_normalize_only_when_a_column_changes() {
    use litchi_sheet::{Column, Row};
    use litchi_xlsb::sheet::settings::{Layout, Resize};

    let book = overlapping_columns();
    let start = || {
        book.edit_worksheet_settings_with_options(Default::default())
            .unwrap()
    };
    let width = |column, value| Resize::Column(Column::new(column).unwrap(), value);
    let mut sizes = [width(3, 2048), Resize::Row(Row::FIRST, 400), width(2, 3072)];
    for change in [false, true] {
        if change {
            sizes[2] = width(2, 4096);
        }
        let mut group = start();
        assert_eq!(group.set_sizes(0, &sizes).unwrap(), [false, true, change]);
        let mut single = start();
        single
            .set_row_layout(
                0,
                Row::FIRST,
                &Layout {
                    size: Some(Some(400)),
                    ..Default::default()
                },
            )
            .unwrap();
        if change {
            single
                .set_column_layout(
                    0,
                    Column::new(2).unwrap(),
                    &Layout {
                        size: Some(Some(4096)),
                        ..Default::default()
                    },
                    None,
                    None,
                )
                .unwrap();
        }
        assert_eq!(
            sheet(group.commit().unwrap().package()),
            sheet(single.commit().unwrap().package())
        );
    }
}

//! Palette allocation on fresh and Excel-authored worksheets.
use super::{FileFormat, Props, appearance_book, fixture, open_owner, property};
use litchi_ops::{BatchItem, BatchMode, ItemResult, Key, create};
use litchi_xls::writer::book::{Color, Font, write};

fn colors(path: &str, font: &str, fill: &str) -> BatchItem<'static> {
    let mut set = BatchItem::new("set");
    set.path = Some(path.to_owned().into());
    set.props = Some(
        Props::new()
            .with(Key::wire("font.color"), font.to_owned())
            .with(Key::wire("fill"), fill.to_owned()),
    );
    set
}

#[test]
fn new_entries_are_private_and_reused_on_replay() {
    let excel =
        include_bytes!("../../../../test-data/microsoft-office/excel/excel-formula-owners.xls");
    for (bytes, sheet) in [(fixture(), "Data"), (excel.to_vec(), "Sheet1")] {
        let book = open_owner(&bytes, false);
        let path = format!("/{sheet}/A1");
        let other = format!("/{sheet}/A2");
        let props = colors(&path, "#123456", "#432165").props.unwrap();
        let first = book.set(&path, props.clone()).unwrap();
        let saved = first.to_bytes().unwrap();
        assert_eq!(first.set(&path, props).unwrap().to_bytes().unwrap(), saved);
        for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
            let change = book
                .batch(
                    [
                        colors(&path, "#123456", "#432165"),
                        colors(&other, "#432165", "#123456"),
                        colors(&path, "#654321", "#ACACAC"),
                        colors(&path, "#123456", "#432165"),
                    ],
                    mode,
                )
                .unwrap();
            let dump = change.file().dump().unwrap();
            let replay = create(FileFormat::Xls)
                .unwrap()
                .batch(dump.items(), mode)
                .unwrap();
            for file in [change.file(), replay.file()] {
                assert_eq!(
                    property(file, &path, "font.color").as_deref(),
                    Some("#123456")
                );
                assert_eq!(property(file, &path, "fill").as_deref(), Some("#432165"));
                assert_eq!(
                    property(file, &other, "font.color").as_deref(),
                    Some("#432165")
                );
                assert_eq!(property(file, &other, "fill").as_deref(), Some("#123456"));
            }
            assert_eq!(
                change
                    .patch()
                    .inverse()
                    .apply(change.file())
                    .unwrap()
                    .to_bytes()
                    .unwrap(),
                bytes
            );
        }
    }
}

#[test]
fn a_full_palette_reports_both_colors_and_preserves_the_font_table() {
    let mut source = appearance_book();
    for slot in 8..64 {
        source.styles.fonts.push(Font {
            color: Color::Indexed(slot),
            ..Font::default()
        });
    }
    let bytes = write(&source).unwrap().package.to_bytes().unwrap();
    let book = open_owner(&bytes, true);
    for mode in [BatchMode::Atomic, BatchMode::BestEffort] {
        let change = book
            .batch(
                [
                    colors("/Data/A1", "#FE0100", "#00FD00"),
                    colors("/Data/A1", "#FE0100", "#00FD00"),
                ],
                mode,
            )
            .unwrap();
        for result in change.value() {
            let ItemResult::Applied(applied) = result else {
                panic!("{result:?}")
            };
            for (from, to) in [("#FE0100", "#FF0000"), ("#00FD00", "#00FF00")] {
                assert!(
                    applied
                        .warnings
                        .iter()
                        .any(|w| w.message().contains(from) && w.message().contains(to)),
                    "{:?}",
                    applied.warnings
                );
            }
        }
        assert_eq!(
            property(change.file(), "/Data/A1", "font.color").as_deref(),
            Some("#FF0000")
        );
        assert_eq!(
            property(change.file(), "/Data/A1", "fill").as_deref(),
            Some("#00FF00")
        );
        assert_eq!(
            change
                .patch()
                .inverse()
                .apply(change.file())
                .unwrap()
                .to_bytes()
                .unwrap(),
            bytes
        );
    }
}

#[test]
fn chart_and_picture_bytes_do_not_exhaust_the_palette() {
    for (bytes, path) in [
        (
            include_bytes!("../../../../test-data/microsoft-office/excel/excel-chart-families.xls")
                .as_slice(),
            "/sheet[1]/A1",
        ),
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-conditional-drawings.xls"
            )
            .as_slice(),
            "/sheet[1]/A1",
        ),
        (
            include_bytes!(
                "../../../../test-data/microsoft-office/excel/excel-values-formulas-chart.xls"
            )
            .as_slice(),
            "/Sheet1/A1",
        ),
    ] {
        let book = open_owner(bytes, true);
        let changed = book.apply(colors(path, "#123456", "#334455")).unwrap();
        assert!(
            changed.value().warnings.is_empty(),
            "{:?}",
            changed.value().warnings
        );
        assert_eq!(
            property(changed.file(), path, "font.color").as_deref(),
            Some("#123456")
        );
        assert_eq!(
            property(changed.file(), path, "fill").as_deref(),
            Some("#334455")
        );
    }
}

#[test]
fn the_same_call_can_claim_a_free_slot_for_an_aggregate_border() {
    let book = open_owner(&fixture(), true);
    for entries in [
        [("fill", "#123456"), ("border.color", "#333333")],
        [("border.color", "#333333"), ("fill", "#123456")],
    ] {
        let change = Props::from_wire(entries).with(Key::wire("border"), "thin");
        let file = book.set("/Data/A1", change).unwrap();
        assert_eq!(
            property(&file, "/Data/A1", "fill").as_deref(),
            Some("#123456")
        );
        assert_eq!(
            property(&file, "/Data/A1", "border.left.color").as_deref(),
            Some("#333333")
        );
    }
}

#[test]
fn table_captions_do_not_reserve_palette_slots() {
    let caption: String = ('\u{408}'..='\u{43f}').collect();
    let book = create(FileFormat::Xls)
        .unwrap()
        .add(
            "/Sheet1",
            litchi_ops::NewNode::wire("table")
                .prop(Key::wire("name"), "Sales")
                .prop(Key::wire("ref"), "A1:B4")
                .prop(Key::wire("columns"), format!("Item,{caption}")),
        )
        .unwrap()
        .file;
    let cell = book
        .apply(colors("/Sheet1/A8", "#123456", "#334455"))
        .unwrap();
    assert!(cell.value().warnings.is_empty());
    assert_eq!(
        property(cell.file(), "/Sheet1/A8", "fill").as_deref(),
        Some("#334455")
    );
}

#[test]
fn automatic_chart_and_shape_colors_keep_their_entries() {
    // The one series of this chart has the automatic color, entry 24.
    let chart = include_bytes!("../../../../test-data/ole/xls/SimpleChart.xls").to_vec();
    // Excel stores the fill of a shape as a scheme index into the palette.
    let mut shape =
        include_bytes!("../../../../test-data/poi/test-data/spreadsheet/44010-TwoCharts.xls")
            .to_vec();
    let fill = shape
        .windows(6)
        .position(|w| w == [0x81, 0x01, 9, 0, 0, 8])
        .unwrap();
    shape[fill + 2] = 62;
    for (bytes, entry, rgb) in [
        (chart, 24, [0x99, 0x99, 0xff]),
        (shape, 62, [0x33, 0x33, 0x99]),
    ] {
        let sets: Vec<_> = (1..=56)
            .map(|i| {
                colors(
                    &format!("/sheet[1]/Z{}", 100 + i),
                    "#000000",
                    &format!("#{:02X}{:02X}77", i * 4, 255 - i * 3),
                )
            })
            .collect();
        let change = open_owner(&bytes, true)
            .batch(&sets, BatchMode::Atomic)
            .unwrap();
        let saved = change.file().to_bytes().unwrap();
        let palette = saved
            .windows(6)
            .position(|w| w == [0x92, 0, 0xe2, 0, 56, 0])
            .unwrap();
        let at = palette + 6 + 4 * (entry - 8);
        assert_eq!(saved[at..at + 3], rgb);
    }
}

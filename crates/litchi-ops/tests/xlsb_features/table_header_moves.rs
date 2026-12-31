//! A table that moves or shows its header row never writes a caption that the
//! caller did not give over a cell that holds something else.

use super::table_headers::{TABLE, filled, office, sales, table, text};
use super::*;
use litchi_ops::batch::{Options, Unsupported};
use litchi_ops::{BatchItem, Key, Props};

const PLACED: &str = "/sheet[2]/table[1]";

fn texts(
    file: &File,
    sheet: &str,
    columns: &str,
    rows: std::ops::RangeInclusive<u32>,
) -> Vec<String> {
    rows.flat_map(|row| columns.chars().map(move |c| format!("{sheet}/{c}{row}")))
        .map(|path| text(file, &path))
        .collect()
}

fn columns(file: &File, path: &str) -> String {
    prop(file, path, "columns").unwrap()
}

/// Every column with its identifier, as stored in the only table part.
fn ids(file: &File) -> Vec<u32> {
    let part = part(&file.to_bytes().unwrap());
    let table =
        litchi_xlsb::package::table::parse_table_part(&part, litchi_xlsb::raw::Limits::DEFAULT);
    table.unwrap().columns.iter().map(|c| c.id).collect()
}

fn part(bytes: &[u8]) -> Vec<u8> {
    let package = litchi_opc::OpcPackage::from_bytes(bytes, Default::default()).unwrap();
    let name = litchi_opc::PackURI::new("/xl/tables/table1.bin").unwrap();
    package.get_part(&name).unwrap().blob().to_vec()
}

#[test]
fn a_moved_table_is_named_by_its_new_header_cells() {
    let file = office("excel-values-formulas-chart");
    let before = texts(&file, "/sheet[2]", "ABCDEF", 1..=12);
    for (range, names, kept) in [
        ("A2:E6", None, [1, 2, 3, 4, 5]),
        ("A3:E7", None, [1, 2, 3, 4, 5]),
        (
            "B1:F5",
            Some("Quantity,Unit price,Total,Category,Column5"),
            [2, 3, 4, 5, 6],
        ),
    ] {
        let commit = file
            .edit(|tx| tx.set(PLACED, props! {Key::wire("ref") => range}))
            .unwrap();
        let moved = reopen(commit.file(), true);
        let mut expected = before.clone();
        if names.is_none() {
            // The new headings turn numbers into text. The sums still
            // refer to those cells but their old results are no longer valid.
            for (column, cell) in [(1, "B6"), (3, "D6")] {
                let path = format!("/sheet[2]/{cell}");
                assert_eq!(
                    prop(&moved, &path, "formula"),
                    prop(&file, &path, "formula")
                );
                assert_eq!(prop(&moved, &path, "cachedValue"), None);
                expected[5 * 6 + column].clear();
            }
        }
        for (old, new) in expected
            .iter()
            .zip(texts(&moved, "/sheet[2]", "ABCDEF", 1..=12))
        {
            assert!(
                old == "(empty)" || *old == new,
                "{range}: {old} became {new}"
            );
        }
        let row = range[1..2].parse().unwrap();
        let shown = names.map_or_else(
            || texts(&moved, "/sheet[2]", "ABCDE", row..=row).join(","),
            str::to_owned,
        );
        assert_eq!(columns(&moved, PLACED), shown);
        assert_eq!(ids(&moved), kept);
        let undone = commit.patch().inverse().apply(commit.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
    }
}

#[test]
fn a_structured_reference_follows_its_column() {
    let file = office("excel-values-formulas-chart");
    let formula = |file: &File| prop(file, "/sheet[3]/B4", "formula").unwrap();
    assert_eq!(formula(&file), "SUM(Table1[Quantity])");
    let moved = file
        .set(PLACED, props! {Key::wire("ref") => "B1:F5"})
        .unwrap();
    for eager in [true, false] {
        assert_eq!(formula(&reopen(&moved, eager)), "SUM(Table1[Quantity])");
    }

    let error = file
        .set(PLACED, props! {Key::wire("Range") => "C1:G5"})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("Range"));
    assert!(error.message().contains("a formula names a column"));
}

#[test]
fn a_moved_table_takes_given_names_and_makes_missing_ones() {
    let file = sales();
    let moved = file
        .set(TABLE, props! {Key::wire("ref") => "B1:D4"})
        .unwrap();
    assert_eq!(columns(&moved, TABLE), "Qty,Cost,Column3");
    assert_eq!(text(&moved, "/Sheet1/D1"), "Column3");
    let named = file
        .set(
            TABLE,
            props! {Key::wire("ref") => "B1:D4", Key::wire("columns") => "x,y,z"},
        )
        .unwrap();
    assert_eq!(
        texts(&named, "/Sheet1", "ABCD", 1..=1),
        ["Item", "x", "y", "z"]
    );
    assert_eq!(ids(&named), [2, 3, 4]);

    // The header row stays where it is.
    let longer = file
        .set(TABLE, props! {Key::wire("ref") => "A1:C9"})
        .unwrap();
    assert_eq!(columns(&longer, TABLE), "Item,Qty,Cost");

    // Without a visible header row no cell changes.
    let hidden = file
        .set(TABLE, props! {Key::wire("headerRow") => false})
        .unwrap();
    let moved = hidden
        .set(TABLE, props! {Key::wire("ref") => "B1:D4"})
        .unwrap();
    assert_eq!(columns(&moved, TABLE), "Qty,Cost,Column3");
    assert_eq!(
        texts(&moved, "/Sheet1", "ABCD", 1..=4),
        texts(&hidden, "/Sheet1", "ABCD", 1..=4)
    );
}

#[test]
fn a_header_row_returns_only_to_free_cells() {
    let file = filled(&[("A1", "Ann"), ("B1", "31"), ("A2", "Bob"), ("B2", "40")]);
    let headless = |columns: Option<&'static str>| {
        let mut node = NewNode::wire("table")
            .prop(Key::wire("ref"), "A1:B3")
            .prop(Key::wire("headerRow"), false);
        if let Some(columns) = columns {
            node = node.prop(Key::wire("columns"), columns);
        }
        file.add("/Sheet1", node).unwrap().file
    };
    assert_eq!(columns(&headless(None), TABLE), "Column1,Column2");

    let named = headless(Some("Name,Age"));
    let error = named
        .set(TABLE, props! {Key::wire("showHeader") => true})
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("showHeader"));
    assert!(error.message().contains("cell A1 "), "{error}");
    let given = named
        .set(
            TABLE,
            props! {Key::wire("headerRow") => true, Key::wire("columns") => "Name,Age"},
        )
        .unwrap();
    assert_eq!(texts(&given, "/Sheet1", "AB", 1..=1), ["Name", "Age"]);

    let free = named
        .set("/Sheet1/A1", props! {Key::wire("value") => "Name"})
        .and_then(|file| file.set("/Sheet1/B1", props! {Key::wire("value") => ""}))
        .and_then(|file| file.set(TABLE, props! {Key::wire("headerRow") => true}))
        .unwrap();
    assert_eq!(texts(&free, "/Sheet1", "AB", 1..=1), ["Name", "Age"]);
}

/// The file of `sales` with one filter value in the first column.
fn filtered() -> File {
    let bytes = sales().to_bytes().unwrap();
    let mut part = part(&bytes);
    let begin = part
        .windows(3)
        .position(|bytes| bytes == [0xA1, 0x01, 16])
        .unwrap();
    let records = [
        &[0xA3, 0x01, 6, 0, 0, 0, 0, 0, 0][..],
        &[0xA5, 0x01, 8, 0, 0, 0, 0, 0, 0, 0, 0],
        &[0xA7, 0x01, 6, 1, 0, 0, 0, b'x', 0],
        &[0xA6, 0x01, 0, 0xA4, 0x01, 0],
    ]
    .concat();
    part.splice(begin + 19..begin + 19, records);
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let name = litchi_opc::PackURI::new("/xl/tables/table1.bin").unwrap();
    package.get_part_mut(&name).unwrap().set_blob(part);
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    litchi_ops::open_bytes(output).unwrap()
}

#[test]
fn hiding_the_header_row_reports_lost_filter_criteria() {
    let file = filtered();
    let mut item = BatchItem::new("set");
    item.path = Some(TABLE.into());
    item.props = Some(Props::new().with(Key::wire("headerRow"), false));
    for policy in [Unsupported::Refuse, Unsupported::Warn] {
        let options = Options::new().unsupported(policy);
        let applied = file.apply_with(&item, &options).unwrap();
        assert_eq!(applied.value().warnings.len(), 1);
        assert!(
            applied.value().warnings[0]
                .message()
                .contains("filter criteria")
        );
        let plain = sales().apply_with(&item, &options).unwrap();
        assert!(plain.value().warnings.is_empty());
    }
    let error = file
        .set(TABLE, props! {Key::wire("ref") => "B1:D4"})
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("ref"));
}

#[test]
fn a_new_table_reports_why_its_range_is_refused() {
    let file = sales();
    let mut item = BatchItem::new("add");
    item.parent = Some("/Sheet1".into());
    item.kind = Some("table".into());
    item.props = Some(
        Props::new()
            .with(Key::wire("Range"), "B2:D4")
            .with(Key::wire("bandedCols"), true),
    );
    let error = file
        .apply_with(&item, &Options::new().unsupported(Unsupported::Warn))
        .unwrap_err();
    assert_eq!(error.code(), Code::UnsupportedProperty);
    assert_eq!(error.property_wire(), Some("Range"));
    assert_eq!(
        error.message(),
        table(&file, "B2:D4").unwrap_err().message()
    );
}

/// Change the parts whose name ends in `suffix`.
fn rewrite(file: &File, suffix: &str, change: &dyn Fn(Vec<u8>) -> Vec<u8>) -> File {
    let bytes = file.to_bytes().unwrap();
    let mut package = litchi_opc::OpcPackage::from_bytes(&bytes, Default::default()).unwrap();
    let names: Vec<_> = package
        .iter_parts()
        .map(|part| part.partname().clone())
        .filter(|name| name.as_str().ends_with(suffix))
        .collect();
    assert!(!names.is_empty());
    for name in names {
        let blob = package.get_part(&name).unwrap().blob().to_vec();
        package.get_part_mut(&name).unwrap().set_blob(change(blob));
    }
    let mut output = Vec::new();
    package.write_to(&mut output).unwrap();
    litchi_ops::open_bytes(output).unwrap()
}

/// The string 6424 left of a number of the second column has the bytes of a
/// reference to the first column of the first table.
#[test]
fn a_move_leaves_cells_that_look_like_a_reference_alone() {
    use litchi_xlsb::raw::{Encoder, Limits, Records, kind};
    let source = rewrite(
        &office("excel-values-formulas-chart"),
        "/sharedStrings.bin",
        &|blob| {
            let mut out = Vec::new();
            let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
            for record in Records::new(&blob, Limits::DEFAULT) {
                let record = record.unwrap();
                let mut payload = record.payload().to_vec();
                if record.kind() == kind::BEGIN_SST {
                    let count = u32::from_le_bytes(payload[4..].try_into().unwrap());
                    payload = [count + 6_500, count + 6_500]
                        .map(u32::to_le_bytes)
                        .concat();
                }
                if record.kind() == kind::END_SST {
                    for _ in 0..6_500 {
                        writer
                            .write_record(kind::SST_ITEM, &[0, 1, 0, 0, 0, b'x', 0])
                            .unwrap();
                    }
                }
                writer.write_record(record.kind(), &payload).unwrap();
            }
            out
        },
    );
    let with_string = |file: &File, index: u32| {
        rewrite(file, "/worksheets/sheet1.bin", &|blob| {
            let mut out = Vec::new();
            let mut writer = Encoder::new(&mut out, Limits::DEFAULT);
            let mut row = 0;
            for record in Records::new(&blob, Limits::DEFAULT) {
                let record = record.unwrap();
                let mut payload = record.payload().to_vec();
                if record.kind() == kind::ROW_HDR {
                    row = payload[0];
                }
                if record.kind() == kind::CELL_ISST && row == 1 && payload[0] == 0 {
                    payload[8..].copy_from_slice(&index.to_le_bytes());
                }
                writer.write_record(record.kind(), &payload).unwrap();
            }
            out
        })
    };
    let right = source
        .set(PLACED, props! {Key::wire("ref") => "B1:F5"})
        .unwrap();
    for index in [6_423, 6_424] {
        for (start, target) in [(&source, "B1:F5"), (&right, "A1:E5")] {
            let start = with_string(start, index);
            assert_eq!(text(&start, "/sheet[2]/A2"), "x");
            let moved = start
                .set(PLACED, props! {Key::wire("ref") => target})
                .unwrap();
            for eager in [true, false] {
                let moved = reopen(&moved, eager);
                assert_eq!(text(&moved, "/sheet[2]/A2"), "x");
                assert_eq!(text(&moved, "/sheet[2]/B2"), "3");
                assert_eq!(
                    prop(&moved, "/sheet[3]/B4", "formula").unwrap(),
                    "SUM(Table1[Quantity])"
                );
            }
        }
    }
}

#[test]
fn a_chart_that_names_a_column_keeps_the_table_in_place() {
    let file = rewrite(
        &office("excel-values-formulas-chart"),
        "/chart1.xml",
        &|blob| {
            let xml = String::from_utf8(blob).unwrap();
            let at = xml.find("<c:f>").unwrap() + 5;
            let end = at + xml[at..].find('<').unwrap();
            format!("{}Table1[Quantity]{}", &xml[..at], &xml[end..]).into_bytes()
        },
    );
    let error = file
        .set(PLACED, props! {Key::wire("ref") => "B1:F5"})
        .unwrap_err();
    assert_eq!(error.property_wire(), Some("ref"));
    assert!(error.message().contains("chart"), "{error}");
    file.set(PLACED, props! {Key::wire("ref") => "A2:E6"})
        .unwrap();
}

#[test]
fn a_replaced_header_formula_gives_one_warning() {
    let file = office("excel-values-formulas-chart");
    let warned = |file: &File, item: &BatchItem<'_>| {
        let applied = file.apply_with(item, &Options::new()).unwrap();
        let count = applied.value().warnings.len();
        assert!((applied.value().warnings.iter()).all(|w| w.message().contains("formula")));
        count
    };
    let mut item = BatchItem::new("set");
    item.path = Some(PLACED.into());
    for (range, count) in [("A2:E6", 1), ("B1:F5", 0)] {
        item.props = Some(Props::new().with(Key::wire("ref"), range));
        assert_eq!(warned(&file, &item), count);
    }
    let file = office("excel-conditional-drawings");
    let mut item = BatchItem::new("add");
    item.parent = Some("/sheet[1]".into());
    item.kind = Some("table".into());
    item.props = Some(Props::new().with(Key::wire("ref"), "B9:B12"));
    assert_eq!(warned(&file, &item), 1);
}

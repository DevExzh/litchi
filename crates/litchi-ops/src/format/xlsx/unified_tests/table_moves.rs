//! Column names and header cells of a table that moves or shows its header
//! row again.
use super::{STRINGS, both, small_sheet, styles, workbook};
use crate::batch::{Options, Unsupported};
use crate::{BatchItem, BatchMode, Code, File, Key, Props, props};
use litchi_xlsx::{Cell, Package};

const ROWS: &str = r#"<row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Sales</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>North</t></is></c><c r="B2"><v>7</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>South</t></is></c><c r="B3"><v>8</v></c></row><row r="4"><c r="A4" t="inlineStr"><is><t>East</t></is></c><c r="B4"><v>9</v></c></row>"#;

fn item(command: &'static str, at: &'static str, props: Props<'static>) -> BatchItem<'static> {
    let mut item = BatchItem::new(command);
    if command == "add" {
        item.parent = Some(at.into());
        item.kind = Some("table".into());
    } else {
        item.path = Some(at.into());
    }
    item.props = Some(props);
    item
}

fn set(at: &'static str, key: &'static str, value: &'static str) -> BatchItem<'static> {
    item("set", at, Props::new().with(Key::wire(key), value))
}

fn tables() -> [File; 2] {
    let bytes = workbook(&[small_sheet("Data", ROWS)], "", STRINGS, &styles());
    both(&bytes).map(|book| {
        File::Xlsx(book)
            .apply(item(
                "add",
                "/Data",
                Props::new().with(Key::wire("ref"), "A1:B3"),
            ))
            .unwrap()
            .into_file()
    })
}

/// The column names and the text of the row they belong to.
fn state(file: &File, row: u32) -> (Vec<String>, Vec<String>) {
    let package = Package::from_bytes(&file.to_bytes().unwrap()).unwrap();
    let (sheet, part) = package.workbook_ref().table("Table1").unwrap().unwrap();
    let cells = (0..2).map(|column| {
        let at = litchi_sheet::Cell::at(row - 1, column).unwrap();
        match sheet.cell(at).unwrap().stored() {
            Some(Cell::Value(value)) => match value {
                litchi_xlsx::Value::Text(text) => text.as_str().to_owned(),
                other => format!("{other:?}"),
            },
            other => format!("{other:?}"),
        }
    });
    let names = part.table().columns.iter().map(|c| c.heading()).collect();
    (names, cells.collect())
}

#[test]
fn a_moved_table_takes_the_names_from_its_new_header_cells() {
    for file in tables() {
        let moved = file.apply(set("/Data/table[1]", "raNge", "A2:B4")).unwrap();
        let expected = ["North", "7"].map(str::to_owned).to_vec();
        assert_eq!(state(moved.file(), 2), (expected.clone(), expected));
        let undone = moved.patch().inverse().apply(moved.file()).unwrap();
        assert_eq!(undone.to_bytes().unwrap(), file.to_bytes().unwrap());
        // Growing at the end keeps the header row.
        let grown = file.apply(set("/Data/table[1]", "ref", "A1:B4")).unwrap();
        assert_eq!(state(grown.file(), 1).0, ["Region", "Sales"]);
    }
}

#[test]
fn a_returning_header_row_writes_the_names_into_free_cells_only() {
    for file in tables() {
        let hidden = file
            .apply(set("/Data/table[1]", "headerRow", "false"))
            .unwrap()
            .into_file();
        let cleared = hidden
            .batch(
                &[
                    set("/Data/A1", "value", ""),
                    set("/Data/table[1]", "headerRow", "true"),
                ],
                BatchMode::Atomic,
            )
            .unwrap();
        let expected = ["Region", "Sales"].map(str::to_owned).to_vec();
        assert_eq!(state(cleared.file(), 1), (expected.clone(), expected));

        let used = hidden
            .apply(set("/Data/B1", "value", "Other"))
            .unwrap()
            .into_file();
        let mut both = set("/Data/table[1]", "headErrow", "true");
        let error = used.apply(&both).unwrap_err();
        assert_eq!(error.code(), Code::UnsupportedProperty);
        assert_eq!(error.property_wire(), Some("headErrow"));
        assert!(error.message().contains("B1"), "{error}");
        both.props = Some(
            Props::from_props(
                props! {Key::wire("headErrow")=>true,Key::wire("showColumnStripes")=>true},
            )
            .unwrap(),
        );
        let commit = used
            .apply_with(&both, &Options::new().unsupported(Unsupported::Warn))
            .unwrap();
        assert_eq!(
            commit.value().warnings[0].property_wire(),
            Some("headErrow")
        );
        let package = Package::from_bytes(&commit.file().to_bytes().unwrap()).unwrap();
        let (_, part) = package.workbook_ref().table("Table1").unwrap().unwrap();
        assert_eq!(part.table().header_row_count, Some(0));
        let style = part.table().style_info.as_ref().unwrap();
        assert_eq!(style.show_column_stripes, Some(true));
    }
}

//! White space in the links of rich cell text.

use litchi_core::Result;
use litchi_ods::document::{RichRun, RichText};
use litchi_ods::{Builder, Cell, CellValue, Package, Row, Sheet};

#[test]
fn a_rich_link_writes_its_white_space_as_plain_characters() -> Result<()> {
    let mut row = Row::new();
    row.push_cell(Cell::new(CellValue::Text("old".into()), "old"))?;
    let mut sheet = Sheet::new("S")?;
    sheet.push_row(row)?;
    let mut builder = Builder::new();
    builder.add_sheet(sheet)?;
    let package = Package::from_bytes(&builder.build()?.to_bytes()?)?;
    for text in ["a  b ", " a\t b"] {
        let mut edit = package.edit()?;
        let link = RichRun::Link {
            text: text.to_string(),
            href: "https://example.com/".to_string(),
        };
        let rich = RichText::new(vec![vec![RichRun::Text("x ".to_string()), link]])?;
        edit.set_rich_cell_text("S", 0, 0, &rich)?;
        let commit = edit.commit()?;
        let workbook = commit.package().workbook()?;
        // Calc drops `text:s` and `text:tab` inside `text:a`.
        let anchor = format!(">{text}</text:a>");
        assert!(workbook.content_xml().contains(&anchor));
        assert_eq!(
            workbook.sheets()[0].rows[0].cells[0].text,
            format!("x {text}")
        );
    }
    Ok(())
}

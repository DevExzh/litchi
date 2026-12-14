//! Source grammar for strict Excel-to-ODS export. The projected workbook
//! cannot account for source fields discarded before conversion.
mod package;
mod styles;
mod xml;

use crate::{Category, Error, Finding, Location, Reason};
use xml::Element;

const SHEET_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET: &str = "/xl/worksheets/sheet1.xml";
const WORKBOOK: &str = "/xl/workbook.xml";
const STYLES: &str = "/xl/styles.xml";
// The entire occupied rectangle, including gaps, must fit on a single
// page at both the default and explicit dimensions tested in Calc.
const ROWS: usize = 16;

type Check<T> = Result<T, Item>;
struct Item {
    name: String,
    category: Category,
}
impl Item {
    fn new(name: impl AsRef<str>) -> Self {
        Self {
            name: name.as_ref().chars().take(192).collect(),
            category: Category::Other,
        }
    }
    fn in_part(mut self, part: &str, category: Category) -> Self {
        self.name = format!("{part} / {}", self.name);
        if self.category == Category::Other {
            self.category = category;
        }
        self
    }
    fn error(self) -> Error {
        Error::LossRefused {
            finding: Box::new(Finding::degraded(
                self.category,
                Location::Document,
                Reason::UnmappedSourceItem { name: self.name },
            )),
        }
    }
}

#[cold]
pub(in crate::sheet) fn admit(
    source: crate::FileFormat,
    input: &[u8],
    options: &crate::Options,
) -> crate::Result<crate::shared::odf::package::StylesXml> {
    if source != crate::FileFormat::Xlsx {
        return Err(Item::new(format!("{source:?} binary workbook")).error());
    }
    // The OPC part graph omits orphan relationship files. Open the physical
    // inventory under the same archive limits and inspect the original XML.
    let pkg = super::super::opc_source_limits(options)
        .and_then(|limits| litchi_opc::phys_pkg::PhysPkgReader::new(input, limits))
        .map_err(|_| Item::new("XLSX package inventory").error())?;
    package::inspect(&pkg, input).map_err(Item::error)?;

    // The worksheet grammar excludes headerFooter. An ODS without a
    // master page would acquire the sheet name and page number in Calc.
    Ok(crate::shared::odf::package::StylesXml {
        automatic_styles: r#"<style:page-layout style:name="pm1"/>"#.into(),
        master_styles: concat!(
            r#"<style:master-page style:name="Default" style:page-layout-name="pm1">"#,
            r#"<style:header style:display="false"/><style:footer style:display="false"/>"#,
            "</style:master-page>",
        )
        .into(),
        ..Default::default()
    })
}

fn sheet_root(root: &Element, tag: &str) -> Check<()> {
    root.root(tag, SHEET_NS)?;
    root.fields(&["xmlns", "xmlns:r"])?;
    if root.attr("xmlns:r").is_some_and(|ns| ns != REL_NS) {
        return Err(root.field("xmlns:r"));
    }
    Ok(())
}

fn workbook(root: &Element, sheet_id: &str) -> Check<()> {
    sheet_root(root, "workbook")?;
    if root.attr("xmlns:r") != Some(REL_NS) {
        return Err(root.field("xmlns:r"));
    }
    if root.children.iter().any(|c| c.name == "definedNames") {
        root.children_are(&["sheets", "definedNames"])?;
        defined_name(&root.children[1]).map_err(|mut e| {
            e.category = Category::DefinedNames;
            e
        })?;
    } else {
        root.children_are(&["sheets"])?;
    }
    let sheets = &root.children[0];
    sheets.exact(&[])?;
    sheets.children_are(&["sheet"])?;
    let sheet = &sheets.children[0];
    sheet.fields(&["name", "sheetId", "r:id"])?;
    let name = sheet.required("name")?;
    if name.is_empty()
        || name.chars().count() > 31
        || !name.chars().all(|c| c.is_alphanumeric() || c == '_')
        || name.as_bytes().windows(7).any(|s| {
            matches!(s, [b'_', b'x' | b'X', _, _, _, _, b'_'])
                && s[2..6].iter().all(u8::is_ascii_hexdigit)
        })
    {
        return Err(sheet.field("name"));
    }
    if sheet.required("sheetId")? != "1" {
        return Err(sheet.field("sheetId"));
    }
    if sheet.required("r:id")? != sheet_id {
        return Err(sheet.field("r:id"));
    }
    sheet.children_are(&[])
}

// One user name matching the absolute column it denotes. No aliases or
// built-ins such as print areas and repeating titles.
fn defined_name(container: &Element) -> Check<()> {
    container.exact(&[])?;
    container.children_are(&["definedName"])?;
    let node = &container.children[0];
    let name = node.required("name")?;
    if !(1..=3).contains(&name.len())
        || !name.bytes().all(|c| c.is_ascii_uppercase())
        || node.text != format!("${}$2", name)
    {
        return Err(Item::new(format!("definedName/@name={name}")));
    }
    node.fields(&["name"])?;
    node.children_are(&[])
}

struct CellFormats {
    uses_second: bool,
    integers_only: bool,
}

fn worksheet(root: &Element) -> Check<CellFormats> {
    sheet_root(root, "worksheet")?;
    root.children_are(&["sheetData"])?;
    let data = root.children.last().ok_or_else(|| Item::new("sheetData"))?;
    data.exact(&[])?;
    if data.children.is_empty() {
        return Err(Item::new("empty sheetData"));
    }
    let mut last_row = 0;
    let mut formats = CellFormats {
        uses_second: false,
        integers_only: true,
    };
    for row in &data.children {
        if row.name != "row" {
            return Err(Item::new(&row.name));
        }
        let r = row.required("r")?;
        last_row = r
            .parse::<usize>()
            .ok()
            .filter(|&n| n > last_row && n <= ROWS && n.to_string() == r)
            .ok_or_else(|| Item::new(format!("row/@r={r}")))?;
        if row.attr("ht").is_some() {
            row.exact(&[("r", r), ("ht", "18"), ("customHeight", "1")])?;
        } else {
            row.exact(&[("r", r)])?;
        }
        if row.children.is_empty() {
            return Err(Item::new(format!("empty row {r}")));
        }
        let mut last_col = 0;
        for cell in &row.children {
            if cell.name != "c" {
                return Err(Item::new(&cell.name));
            }
            cell.fields(&["r", "t", "s"])?;
            let address = cell.required("r")?;
            last_col = address
                .strip_suffix(r)
                .and_then(|col| match col {
                    "A" => Some(1),
                    "B" => Some(2),
                    "C" => Some(3),
                    _ => None,
                })
                .filter(|&n| n > last_col)
                .ok_or_else(|| Item::new(format!("c/@r={address}")))?;
            if cell.attr("t").is_some_and(|t| t != "n") {
                return Err(cell.field("t"));
            }
            match cell.attr("s") {
                None | Some("0") => {},
                Some("1") => formats.uses_second = true,
                _ => return Err(cell.field("s")),
            }
            cell.children_are(&["v"])?;
            let v = &cell.children[0];
            v.leaf(&[])?;
            if !plain_decimal(&v.text) {
                return Err(Item::new(format!("c[{address}]/v")));
            }
            if v.text.len() > 7 {
                return Err(Item {
                    name: format!("c[{address}]/v printed width"),
                    category: Category::Dimensions,
                });
            }
            if cell.attr("s") == Some("1") {
                formats.integers_only &= !v.text.contains('.');
            }
        }
    }
    Ok(formats)
}

fn plain_decimal(raw: &str) -> bool {
    let mut parts = raw.strip_prefix('-').unwrap_or(raw).split('.');
    let digits = |s: &str| !s.is_empty() && s.bytes().all(|b| b.is_ascii_digit());
    parts.next().is_some_and(digits) && parts.next().is_none_or(digits) && parts.next().is_none()
}

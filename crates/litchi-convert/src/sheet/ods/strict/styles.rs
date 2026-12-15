//! Complete style-record shapes. The Normal XF must be neutral; a second
//! cell XF may set exactly one verified property with an explicit apply flag.
use super::{Category, CellFormats, Check, Element, Item, SHEET_NS};

const BASE: &[(&str, &str)] = &[
    ("numFmtId", "0"),
    ("fontId", "0"),
    ("fillId", "0"),
    ("borderId", "0"),
];

pub(super) fn inspect(root: &Element, formats: CellFormats) -> Check<()> {
    root.root("styleSheet", SHEET_NS)?;
    root.exact(&[("xmlns", SHEET_NS)])?;
    let mut parts = root.children.as_slice();
    if let Some(first) = parts.first()
        && first.name == "numFmts"
    {
        first.leaf(&[("count", "0")])?;
        parts = &parts[1..];
    }
    let names = [
        "fonts",
        "fills",
        "borders",
        "cellStyleXfs",
        "cellXfs",
        "cellStyles",
    ];
    for (i, node) in parts.iter().enumerate() {
        if names.get(i).copied() != Some(node.name.as_str()) {
            return Err(Item::new(&node.name));
        }
    }
    let [fonts, fills, borders, parents, cells, styles] = parts else {
        return Err(Item::new(names[parts.len()]));
    };
    let extra_font = fonts.children.len() == 2;
    check_fonts(fonts, extra_font).map_err(|e| e.in_part("fonts", Category::Fonts))?;
    fills.exact(&[("count", "2")])?;
    fills.children_are(&["fill", "fill"])?;
    for (fill, pattern) in fills.children.iter().zip(["none", "gray125"]) {
        fill.exact(&[])?;
        fill.children_are(&["patternFill"])?;
        fill.children[0].leaf(&[("patternType", pattern)])?;
    }
    borders.exact(&[("count", "1")])?;
    borders.children_are(&["border"])?;
    let border = &borders.children[0];
    border.exact(&[])?;
    border.children_are(&["left", "right", "top", "bottom", "diagonal"])?;
    for edge in &border.children {
        edge.leaf(&[])?;
    }
    parents.exact(&[("count", "1")])?;
    parents.children_are(&["xf"])?;
    parents.children[0]
        .leaf(BASE)
        .map_err(|e| e.in_part("cellStyleXfs", Category::CellStyles))?;
    styles.exact(&[("count", "1")])?;
    styles.children_are(&["cellStyle"])?;
    styles.children[0].leaf(&[("name", "Normal"), ("xfId", "0"), ("builtinId", "0")])?;
    check_cells(cells, formats, extra_font).map_err(|e| e.in_part("cellXfs", Category::CellStyles))
}

fn check_fonts(fonts: &Element, extra: bool) -> Check<()> {
    if extra {
        fonts.exact(&[("count", "2")])?;
        fonts.children_are(&["font", "font"])?;
    } else {
        fonts.exact(&[("count", "1")])?;
        fonts.children_are(&["font"])?;
    }
    for (font, size) in fonts.children.iter().zip(["11", "10"]) {
        font.exact(&[])?;
        font.children_are(&["sz", "name"])?;
        font.children[0].leaf(&[("val", size)])?;
        font.children[1].leaf(&[("val", "Calibri")])?;
    }
    Ok(())
}

fn check_cells(cells: &Element, formats: CellFormats, extra_font: bool) -> Check<()> {
    if cells.children.len() == 2 {
        cells.exact(&[("count", "2")])?;
        cells.children_are(&["xf", "xf"])?;
    } else {
        cells.exact(&[("count", "1")])?;
        cells.children_are(&["xf"])?;
        if formats.uses_second {
            return Err(Item::new("c/@s=1"));
        }
    }
    let mut base = BASE.to_vec();
    base.push(("xfId", "0"));
    cells.children[0].leaf(&base)?;
    let Some(xf) = cells.children.get(1) else {
        return Ok(());
    };
    if xf.attr("applyAlignment").is_some() {
        base.push(("applyAlignment", "1"));
        xf.exact(&base)?;
        xf.children_are(&["alignment"])?;
        let alignment = &xf.children[0];
        let value = alignment.required("horizontal")?;
        if !matches!(value, "left" | "right" | "center") {
            return Err(alignment.field("horizontal"));
        }
        return alignment.leaf(&[("horizontal", value)]);
    }
    if xf.attr("applyFont").is_some() && extra_font {
        base[1] = ("fontId", "1");
        base.push(("applyFont", "1"));
    } else if xf.attr("applyNumberFormat").is_some() {
        if xf.attr("numFmtId") == Some("1") && formats.integers_only {
            base[0] = ("numFmtId", "1");
        }
        base.push(("applyNumberFormat", "1"));
    }
    xf.leaf(&base)
}

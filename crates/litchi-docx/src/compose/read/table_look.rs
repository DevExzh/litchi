//! Which rows and columns of a table its style formats apart.

use super::dom::Node;
use super::props::{self, enabled};
use super::{Aspect, Reader};
use crate::compose::model::{
    BorderStyle, Cell, CellVerticalAlign, Row, RowProps, Shading, Style, TableAlignment,
    TableBorders, TableProps,
};

fn visible(b: TableBorders) -> TableBorders {
    let mut b = b;
    for edge in [&mut b.top, &mut b.left, &mut b.bottom, &mut b.right] {
        edge.take_if(|line| line.style == BorderStyle::None);
    }
    b
}

/// Only an edge visible after cell overrides can be lost.
fn changes_lines(
    base: TableBorders,
    row: TableBorders,
    cells: &[Cell],
    first: bool,
    last: bool,
) -> bool {
    let changed = row.over(base);
    cells.iter().enumerate().any(|(i, cell)| {
        let edges = [first, i == 0, last, i + 1 == cells.len()];
        let direct = cell.props.borders;
        visible(changed.for_cell(direct, edges)) != visible(base.for_cell(direct, edges))
    })
}

/// Keep the direct cell properties separately from the table's own
/// defaults. Only report an effect we can establish on an actual cell.
#[derive(Default)]
pub(super) struct Defaults {
    whole: CellStyle,
    first: CellStyle,
    compared: u16,
}

#[derive(Default)]
struct CellStyle {
    borders: TableBorders,
    fill: Option<Shading>,
    align: Option<CellVerticalAlign>,
}

impl CellStyle {
    fn read(node: Option<Node<'_>>) -> Self {
        Self {
            borders: props::table_borders(node.and_then(|n| n.child("tcBorders"))),
            fill: props::shading(node.and_then(|n| n.child("shd"))),
            align: node.and_then(props::vertical_align),
        }
    }
}

fn fill_visible(value: Option<Shading>) -> Option<Shading> {
    use crate::compose::model::ShadingPattern;
    let mut shading = value?;
    match shading.pattern {
        ShadingPattern::NIL => return None,
        ShadingPattern(0) if shading.fill.is_none() => return None,
        ShadingPattern(0) => shading.color = None,
        ShadingPattern(1) => shading.fill = None,
        _ => {},
    }
    Some(shading)
}

/// Only these properties participate in the comparison on actual cells.
/// A mixed part still needs the ordinary finding for its other properties.
fn compared_cells(cells: Node<'_>) -> bool {
    cells.elements().all(|item| match item.name() {
        "shd" => {
            item.attr("val")
                .and_then(crate::compose::vocab::parse_shading)
                .is_some()
                && item.attr("themeFill").is_none()
                && item.attr("themeColor").is_none()
        },
        "vAlign" => props::vertical_align(cells).is_some(),
        "tcBorders" => item.elements().all(|line| {
            matches!(
                line.name(),
                "top" | "bottom" | "left" | "right" | "start" | "end"
            ) && props::border(Some(line)).is_some()
                && line.attr("themeColor").is_none()
        }),
        _ => false,
    })
}

impl Defaults {
    pub(super) fn read(style: Node<'_>) -> Option<Box<Self>> {
        let whole = style.child("tcPr");
        let mut parts = style
            .children_named("tblStylePr")
            .filter(|part| part.attr("type") == Some("firstRow"));
        let part = parts.next();
        let first = part.and_then(|part| part.child("tcPr"));
        (whole.is_some() || first.is_some()).then(|| {
            let mut compared = 0;
            if whole.is_some_and(compared_cells) && style.child("trPr").is_none() {
                compared |= CELLS;
            }
            if parts.next().is_none()
                && part.is_some_and(|part| {
                    part.elements()
                        .all(|n| n.name() == "tcPr" && compared_cells(n))
                })
            {
                compared |= FIRST_ROW;
            }
            Box::new(Self {
                whole: CellStyle::read(whole),
                first: CellStyle::read(first),
                compared,
            })
        })
    }

    pub(super) fn losses(
        &self,
        table: &TableProps,
        rows: &[Row],
        shown: u16,
        styles: &[Style],
        mut style: Option<usize>,
    ) -> (bool, bool) {
        let mut fill = table.shading;
        let mut borders = table.borders;
        for _ in 0..64 {
            let Some(parent) = style.and_then(|index| styles.get(index)) else {
                break;
            };
            if let Some(t) = &parent.table {
                fill = fill.or(t.shading);
                borders = borders.over(t.borders);
            }
            style = parent.based_on;
        }
        let mut losses = (false, false);
        for (r, row) in rows.iter().enumerate() {
            let first = r == 0 && shown & FIRST_ROW != 0;
            for (c, cell) in row.cells.iter().enumerate() {
                let direct = &cell.props;
                let edges = [
                    r == 0,
                    c == 0,
                    r + 1 == rows.len(),
                    c + 1 == row.cells.len(),
                ];
                let base = borders.for_cell(direct.borders, edges);
                let whole = direct.borders.over(self.whole.borders);
                let styled = if first {
                    direct.borders.over(self.first.borders).over(whole)
                } else {
                    whole
                };
                let actual = visible(borders.for_cell(styled, edges));
                if actual != visible(base) {
                    if first && actual != visible(borders.for_cell(whole, edges)) {
                        losses.1 = true;
                    } else {
                        losses.0 = true;
                    }
                }
                if direct.vertical_align.is_none() {
                    if first && let Some(align) = self.first.align {
                        losses.1 |= align != CellVerticalAlign::Top;
                    } else if let Some(align) = self.whole.align {
                        losses.0 |= align != CellVerticalAlign::Top;
                    }
                }
                if direct.shading.is_none() {
                    if first && self.first.fill.is_some() {
                        losses.1 |= fill_visible(self.first.fill) != fill_visible(fill);
                    } else if self.whole.fill.is_some() {
                        losses.0 |= fill_visible(self.whole.fill) != fill_visible(fill);
                    }
                }
            }
        }
        losses
    }
}

impl Reader<'_, '_> {
    pub(super) fn check_table_style(&mut self, node: Node<'_>, table: &TableProps, rows: &[Row]) {
        let style = table.style.or(self.default_table_style);
        if style.is_none() || self.conditional_styles.is_empty() && self.default_cells.is_none() {
            return;
        }
        let shown = shown(node.child("tblPr"));
        let mut parts = 0;
        let mut compared = 0;
        if style == self.default_table_style
            && let Some(defaults) = &self.default_cells
            && rows.iter().any(|row| !row.cells.is_empty())
        {
            let (whole, first) = defaults.losses(table, rows, shown, &self.model.styles, style);
            if whole {
                parts |= CELLS;
            }
            if first {
                parts |= FIRST_ROW;
            }
            compared = defaults.compared;
        }
        // Only a named style and its parents had unconditional findings.
        // For an implicit default, rely on the effects checked above.
        let mut style = table.style;
        for _ in 0..64 {
            let Some(index) = style else { break };
            parts |= self.conditional_styles.get(index).copied().unwrap_or(0) & !compared;
            // The comparison only sees the default style's own cell properties.
            compared = 0;
            style = self.model.styles.get(index).and_then(|s| s.based_on);
        }
        if parts & shown != 0 {
            self.conditional_tables = self.conditional_tables.saturating_add(1);
        }
        if parts & CELLS != 0 {
            self.ids
                .unread
                .note(Aspect::Tables, "table style cell and row formatting");
        }
    }

    /// Word often repeats table properties on every row. Count only overrides.
    pub(super) fn row_properties(
        &self,
        row: Node<'_>,
        table: &TableProps,
        cells: &[Cell],
        first: bool,
        last: bool,
    ) -> RowProps {
        let properties = row.child("trPr");
        let spacing = properties.and_then(|p| props::twips_width(p.child("tblCellSpacing")));
        let alignment = properties
            .and_then(|p| p.child_val("jc"))
            .map(|value| match value {
                "center" => TableAlignment::Center,
                "right" | "end" => TableAlignment::Right,
                _ => TableAlignment::Left,
            });
        let exceptions = row.child("tblPrEx").and_then(|p| p.child("tblBorders"));
        if spacing.is_some() || alignment.is_some() || exceptions.is_some() {
            let mut space = table.cell_spacing;
            let mut align = table.alignment;
            let mut borders = table.borders;
            let mut style = table.style.or(self.default_table_style);
            for _ in 0..64 {
                let Some(parent) = style.and_then(|i| self.model.styles.get(i)) else {
                    break;
                };
                if let Some(t) = &parent.table {
                    space = space.or(t.cell_spacing);
                    align = align.or(t.alignment);
                    borders = borders.over(t.borders);
                }
                style = parent.based_on;
            }
            if spacing.is_some_and(|own| own != space.unwrap_or(0)) {
                self.ids.unread.note(Aspect::Tables, "row cell spacing");
            }
            if alignment.is_some_and(|own| own != align.unwrap_or(TableAlignment::Left)) {
                self.ids.unread.note(Aspect::Tables, "row alignment");
            }
            if let Some(exceptions) = exceptions {
                let own = props::table_borders(Some(exceptions));
                if changes_lines(borders, own, cells, first, last) {
                    self.ids.unread.note(Aspect::Tables, "row table borders");
                }
            }
        }
        props::row(properties, &self.ids)
    }
}

const FIRST_ROW: u16 = 0x20;
const LAST_ROW: u16 = 0x40;
const FIRST_COLUMN: u16 = 0x80;
const LAST_COLUMN: u16 = 0x100;
const NO_ROW_BANDS: u16 = 0x200;
const NO_COLUMN_BANDS: u16 = 0x400;
/// The bits of the band switches that a style mask and a look share.
const BANDS: u16 = NO_ROW_BANDS | NO_COLUMN_BANDS;
const WHOLE: u16 = 1;
/// The cells or rows of the whole table, whatever its look.
const CELLS: u16 = 2;

/// The parts of a table that `style` formats apart.
pub(super) fn parts(style: Node<'_>) -> u16 {
    let whole = if formats_cells(style) { CELLS } else { 0 };
    style
        .children_named("tblStylePr")
        .filter(|part| {
            part.elements()
                .any(|props| props.elements().next().is_some())
        })
        .fold(whole, |parts, part| {
            parts
                | match part.attr("type") {
                    Some("firstRow") => FIRST_ROW,
                    Some("lastRow") => LAST_ROW,
                    Some("firstCol") => FIRST_COLUMN,
                    Some("lastCol") => LAST_COLUMN,
                    Some("band1Horz" | "band2Horz") => NO_ROW_BANDS,
                    Some("band1Vert" | "band2Vert") => NO_COLUMN_BANDS,
                    Some("neCell") => corner(FIRST_ROW, LAST_COLUMN),
                    Some("nwCell") => corner(FIRST_ROW, FIRST_COLUMN),
                    Some("seCell") => corner(LAST_ROW, LAST_COLUMN),
                    Some("swCell") => corner(LAST_ROW, FIRST_COLUMN),
                    _ => WHOLE,
                }
        })
}

fn spacing<'a>(container: Option<Node<'a>>) -> Option<&'a str> {
    container?.child("tblCellSpacing")?.attr("w")
}

/// Whether `style` formats the cells or rows of the whole table.
fn formats_cells(style: Node<'_>) -> bool {
    let cells = style.child("tcPr").is_some_and(|cells| {
        cells.elements().any(|element| match element.name() {
            "tcW" => false,
            "tcBorders" | "tcMar" => element.elements().next().is_some(),
            "vAlign" => element.attr("val") != Some("top"),
            "shd" => {
                !matches!(element.attr("val"), Some("clear" | "nil"))
                    || !matches!(element.attr("fill"), None | Some("auto"))
            },
            _ => enabled(element),
        })
    });
    let rows = style.child("trPr").is_some_and(|rows| {
        rows.elements().any(|element| match element.name() {
            // Word repeats the cell spacing of the table on its rows.
            "tblCellSpacing" => spacing(Some(rows)) != spacing(style.child("tblPr")),
            _ => enabled(element),
        })
    });
    cells || rows
}

/// A bit of its own for the corner of a row and a column.
const fn corner(row: u16, column: u16) -> u16 {
    match (row == FIRST_ROW, column == FIRST_COLUMN) {
        (true, true) => 0x1000,
        (true, false) => 0x2000,
        (false, true) => 0x4000,
        (false, false) => 0x8000,
    }
}

/// The parts that the table with these properties shows.
pub(super) fn shown(properties: Option<Node<'_>>) -> u16 {
    // Word shows the first row, the first column and row bands by default.
    let mut look = FIRST_ROW | FIRST_COLUMN | NO_COLUMN_BANDS;
    if let Some(node) = properties.and_then(|node| node.child("tblLook")) {
        if let Some(value) = node
            .attr("val")
            .and_then(|value| u16::from_str_radix(value, 16).ok())
        {
            look = value;
        }
        for (name, bit) in [
            ("firstRow", FIRST_ROW),
            ("lastRow", LAST_ROW),
            ("firstColumn", FIRST_COLUMN),
            ("lastColumn", LAST_COLUMN),
            ("noHBand", NO_ROW_BANDS),
            ("noVBand", NO_COLUMN_BANDS),
        ] {
            match node.attr(name) {
                Some("1" | "true" | "on") => look |= bit,
                Some(_) => look &= !bit,
                None => {},
            }
        }
    }
    let mut shown = WHOLE | (look & (FIRST_ROW | LAST_ROW | FIRST_COLUMN | LAST_COLUMN));
    shown |= !look & BANDS;
    for (row, column) in [
        (FIRST_ROW, FIRST_COLUMN),
        (FIRST_ROW, LAST_COLUMN),
        (LAST_ROW, FIRST_COLUMN),
        (LAST_ROW, LAST_COLUMN),
    ] {
        if look & row != 0 && look & column != 0 {
            shown |= corner(row, column);
        }
    }
    shown
}

#[cfg(test)]
mod tests {
    use super::super::dom;
    use super::{CELLS, parts, shown};

    fn shows(style: &str, look: &str) -> bool {
        let xml = format!("<root><style>{style}</style><tblPr>{look}</tblPr></root>");
        let tree = dom::parse(xml.as_bytes()).unwrap();
        let root = tree.root();
        parts(root.child("style").unwrap()) & shown(root.child("tblPr")) != 0
    }

    #[test]
    fn a_table_shows_the_parts_that_its_look_switches_on() {
        let first = r#"<tblStylePr type="firstRow"><rPr><b/></rPr></tblStylePr>"#;
        let bands = r#"<tblStylePr type="band1Vert"><rPr><b/></rPr></tblStylePr>"#;
        let corner = r#"<tblStylePr type="seCell"><rPr><b/></rPr></tblStylePr>"#;
        for (style, look, expected) in [
            ("", r#"<tblLook val="01E0"/>"#, false),
            (first, "", true),
            (r#"<tblStylePr type="firstRow"/>"#, "", false),
            (bands, "", false),
            (first, r#"<tblLook val="0000"/>"#, false),
            (first, r#"<tblLook val="0600"/>"#, false),
            (first, r#"<tblLook val="0020"/>"#, true),
            (first, r#"<tblLook val="0020" firstRow="0"/>"#, false),
            (first, r#"<tblLook firstRow="1"/>"#, true),
            (bands, r#"<tblLook val="0400"/>"#, false),
            (bands, r#"<tblLook val="0000"/>"#, true),
            (corner, r#"<tblLook val="0140"/>"#, true),
            (corner, r#"<tblLook val="0100"/>"#, false),
        ] {
            assert_eq!(shows(style, look), expected, "{style} {look}");
        }
    }

    #[test]
    fn a_style_formats_the_cells_of_the_whole_table() {
        for (style, expected) in [
            ("<tcPr/><trPr/>", false),
            (r#"<tcPr><tcW w="0"/><vAlign val="top"/></tcPr>"#, false),
            (r#"<tcPr><shd val="clear" fill="auto"/></tcPr>"#, false),
            (r#"<tcPr><shd val="clear" fill="FFF2CC"/></tcPr>"#, true),
            (r#"<tcPr><vAlign val="bottom"/></tcPr>"#, true),
            (r#"<trPr><jc val="center"/></trPr>"#, true),
            (
                r#"<tblPr><tblCellSpacing w="20"/></tblPr><trPr><tblCellSpacing w="20"/></trPr>"#,
                false,
            ),
            (r#"<trPr><tblCellSpacing w="20"/></trPr>"#, true),
        ] {
            let xml = format!("<style>{style}</style>");
            let tree = dom::parse(xml.as_bytes()).unwrap();
            assert_eq!(parts(tree.root()) & CELLS != 0, expected, "{style}");
        }
    }
}

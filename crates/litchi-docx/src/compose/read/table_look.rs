//! Cell formatting from the default or named table style and its regions.

mod colors;
mod regions;
mod text;

use text::Text;
pub(super) use text::TextResolver;

use super::dom::Node;
use super::props::{self, enabled};
use super::{Aspect, Reader};
use crate::compose::{
    CellMargins, CellVerticalAlign, Row, Shading, ShadingPattern, Style, TableAlignment,
    TableBorders, TableProps,
};
use regions::{Bands, Look, ORDER};

#[derive(Default, Clone, Copy, PartialEq)]
struct Format {
    borders: TableBorders,
    margins: CellMargins,
    fill: Option<Shading>,
    align: Option<CellVerticalAlign>,
    text: Text,
    lost: bool,
}

impl Format {
    fn read(part: Node<'_>, conditional: bool, context: &TextResolver<'_>) -> Self {
        let tc = part.child("tcPr");
        let tbl = part.child("tblPr");
        let mut format = if conditional {
            Self::table(tbl, context)
        } else {
            Self::default()
        };
        if let Some(tc) = tc {
            // Word retains tcBorders at the style root but draws its
            // tblBorders. A conditional region does draw its tcBorders.
            if conditional {
                let borders = tc.child("tcBorders");
                let mut own = props::table_borders(borders);
                format.lost |= context.borders(borders, &mut own);
                format.borders = own.over(format.borders);
            }
            let mut fill = props::shading(tc.child("shd"));
            format.lost |= context.shading(tc.child("shd"), &mut fill);
            format.fill = fill.or(format.fill);
            format.margins = props::margins(tc.child("tcMar")).over(format.margins);
            format.align = props::vertical_align(tc);
            format.lost |= tc.elements().any(|item| match item.name() {
                "tcW" => false,
                "shd" => item
                    .attr("val")
                    .and_then(crate::compose::vocab::parse_shading)
                    .is_none(),
                "tcMar" => item
                    .elements()
                    .any(|side| props::twips_width(Some(side)).is_none()),
                "tcBorders" => item.elements().any(|line| {
                    (props::border(Some(line)).is_none()
                        || !matches!(
                            line.name(),
                            "top"
                                | "bottom"
                                | "left"
                                | "right"
                                | "start"
                                | "end"
                                | "insideH"
                                | "insideV"
                        ))
                        && !matches!(line.attr("val"), Some("nil" | "none"))
                }),
                "vAlign" => format.align.is_none(),
                _ => enabled(item),
            });
        }
        if let Some(row) = part.child("trPr") {
            // Word often repeats a table's cell spacing on its rows.
            format.lost |= row.elements().any(|n| match n.name() {
                "jc" => {
                    !matches!(n.attr("val"), Some("left" | "start"))
                        && n.attr("val") != tbl.and_then(|t| t.child_val("jc"))
                },
                "tblCellSpacing" => {
                    n.attr("w")
                        != tbl
                            .and_then(|t| t.child("tblCellSpacing"))
                            .and_then(|s| s.attr("w"))
                },
                _ => enabled(n),
            });
        }
        if let Some(run) = part.child("rPr") {
            format.text = Text::read(run);
            format.lost |= context.invalid_text(run);
        }
        if conditional {
            format.lost |= part.elements().any(|p| match p.name() {
                "trPr" | "tcPr" => false,
                "rPr" => p.elements().any(|v| {
                    !matches!(
                        v.name(),
                        "b" | "bCs" | "i" | "iCs" | "sz" | "szCs" | "color"
                    )
                }),
                "tblPr" => p
                    .elements()
                    .any(|v| !matches!(v.name(), "tblBorders" | "tblCellMar" | "shd")),
                _ => p.elements().next().is_some(),
            });
        }
        format.fill = format.fill.map(uniform);
        format
    }

    fn table(node: Option<Node<'_>>, context: &TextResolver<'_>) -> Self {
        let Some(t) = node else {
            return Self::default();
        };
        let mut borders = props::table_borders(t.child("tblBorders"));
        let lost = context.borders(t.child("tblBorders"), &mut borders);
        Self {
            borders,
            lost,
            margins: props::margins(t.child("tblCellMar")),
            ..Self::default()
        }
    }

    fn overlay(&mut self, layer: &Self) {
        self.borders = layer.borders.over(self.borders);
        self.margins = layer.margins.over(self.margins);
        self.fill = layer.fill.or(self.fill);
        self.align = layer.align.or(self.align);
        self.text.overlay(&layer.text);
        self.lost |= layer.lost;
    }
}

#[derive(Default)]
struct Regions {
    bands: Bands,
    layers: Vec<(usize, Format)>,
    inside_horizontal: Option<crate::compose::Border>,
    unknown: bool,
}

impl Regions {
    fn add(&mut self, index: usize, format: &Format) {
        if *format == Format::default() {
            return;
        }
        let pos = self.layers.partition_point(|(i, _)| *i < index);
        if let Some((_, old)) = self.layers.get_mut(pos).filter(|(i, _)| *i == index) {
            old.overlay(format);
        } else {
            self.layers.insert(pos, (index, *format));
        }
    }
}

#[derive(Default)]
struct Definition {
    // The style names itself as its parent.
    own_parent: bool,
    own: Regions,
    resolved: Option<Regions>,
}

#[derive(Default)]
pub(super) struct Styles {
    default: Option<usize>,
    entries: Vec<Option<Box<Definition>>>,
}

impl Styles {
    pub(super) fn insert(
        &mut self,
        index: usize,
        node: Node<'_>,
        default: bool,
        table: &mut TableProps,
        context: &TextResolver<'_>,
    ) {
        if default {
            self.default.get_or_insert(index);
        }
        let mut entry = Box::<Definition>::default();
        entry.own_parent = node
            .child_val("basedOn")
            .is_some_and(|id| node.attr("styleId") == Some(id));
        let own = &mut entry.own;
        own.bands.read(node.child("tblPr"));
        let mut root = Format::read(node, false, context);
        if let Some(t) = node.child("tblPr") {
            root.lost |= context.borders(t.child("tblBorders"), &mut table.borders);
        }
        own.add(0, &root);
        for part in node.children_named("tblStylePr") {
            let name = part.attr("type");
            if let Some(region) = ORDER.iter().position(|n| Some(*n) == name) {
                // Word takes the whole-table layer from the style root.
                if region != 0 {
                    own.add(region, &Format::read(part, true, context));
                }
            } else if part.elements().any(|p| p.elements().next().is_some()) {
                own.unknown = true;
            }
        }
        self.entries
            .resize_with(self.entries.len().max(index + 1), || None);
        self.entries[index] = Some(entry);
    }

    fn resolve(&mut self, styles: &[Style], index: Option<usize>) -> Option<&Regions> {
        let index = index.or(self.default)?;
        if self.entries.get(index)?.as_ref()?.resolved.is_none() {
            let mut result = Regions::default();
            let mut chain = Vec::new();
            let mut next = Some(index);
            while let Some(i) = next {
                if chain.len() == 64
                    || chain.contains(&i)
                    || self.entries.get(i).is_none_or(Option::is_none)
                {
                    result.unknown = true;
                    break;
                }
                chain.push(i);
                next = styles[i].based_on;
                if self.entries[i].as_ref()?.own_parent {
                    result.unknown = true;
                }
            }
            for &i in chain.iter().rev() {
                let own = &self.entries[i].as_ref()?.own;
                result.bands.overlay(own.bands);
                if let Some(t) = &styles[i].table {
                    result.inside_horizontal =
                        t.borders.inside_horizontal.or(result.inside_horizontal);
                }
                result.unknown |= own.unknown;
                for (at, layer) in &own.layers {
                    result.add(*at, layer);
                }
            }
            self.entries[index].as_mut()?.resolved = Some(result);
        }
        self.entries[index].as_ref()?.resolved.as_ref()
    }
}

impl Reader<'_, '_> {
    fn table_layout(&self, table: &TableProps) -> (TableAlignment, i32) {
        let mut align = table.alignment;
        let mut space = table.cell_spacing;
        let mut style = table.style.or(self.table_styles.default);
        for _ in 0..64 {
            let Some(parent) = style.and_then(|i| self.model.styles.get(i)) else {
                break;
            };
            if let Some(t) = &parent.table {
                align = align.or(t.alignment);
                space = space.or(t.cell_spacing);
            }
            style = parent.based_on;
        }
        (align.unwrap_or(TableAlignment::Left), space.unwrap_or(0))
    }

    /// Keep an explicit left alignment when it cancels a style's alignment.
    pub(super) fn table_defaults(&self, node: Option<Node<'_>>) -> TableProps {
        let mut table = props::table(node, &self.ids);
        if table.alignment == Some(TableAlignment::Left) {
            table.alignment = None;
            if self.table_layout(&table).0 != TableAlignment::Left {
                table.alignment = Some(TableAlignment::Left);
            }
        }
        table
    }

    /// Row exceptions replace table defaults. The output formats use one
    /// alignment and spacing for the table, so report only actual differences.
    pub(super) fn check_row_layout(
        &self,
        row: Node<'_>,
        table: &TableProps,
        cached: &mut Option<(TableAlignment, i32)>,
    ) {
        let tr = row.child("trPr");
        let exceptions = row.child("tblPrEx");
        let property = |name| {
            tr.and_then(|n| n.child(name))
                .or_else(|| exceptions?.child(name))
        };
        let alignment = property("jc");
        let spacing = property("tblCellSpacing");
        if alignment.is_none() && spacing.is_none() {
            return;
        }
        let (base, gap) = *cached.get_or_insert_with(|| self.table_layout(table));
        if let Some(a) = alignment {
            let value = a.attr("val").and_then(props::table_alignment);
            if value != Some(base) {
                self.ids.unread.note(Aspect::Tables, "row alignment");
            }
        }
        if spacing.is_some() && props::twips_width(spacing) != Some(gap) {
            self.ids.unread.note(Aspect::Tables, "row cell spacing");
        }
    }

    pub(super) fn apply_table_style(
        &mut self,
        properties: Option<Node<'_>>,
        table: &TableProps,
        nodes: &[Node<'_>],
        rows: &mut [Row],
    ) {
        // Word shows no formatting for a style the document does not hold, so
        // nothing is lost there.
        if properties.is_some_and(|p| p.child("tblStyle").is_some())
            && table
                .style
                .and_then(|i| self.model.styles.get(i))
                .is_some_and(|style| style.table.is_none())
        {
            self.ids
                .unread
                .note(Aspect::Tables, "unresolved table style");
        }
        let Some(style) = self.table_styles.resolve(&self.model.styles, table.style) else {
            return;
        };
        let look = Look::new(properties, rows, style.bands);
        let (mut whole, mut conditional) = (false, style.unknown);
        let height = rows.len();
        let mut last = None;
        for (r, (row, node)) in rows.iter_mut().zip(nodes).enumerate() {
            let exceptions = node.child("tblPrEx");
            if style.layers.is_empty() && exceptions.is_none() {
                continue;
            }
            let horizontal = look.row(r, height);
            let width = row.cells.len();
            let row_format = Format::table(exceptions, &self.table_text);
            whole |= row_format.lost && width != 0;
            for (c, cell) in row.cells.iter_mut().enumerate() {
                let vertical = look.column(c, width);
                // A row exception changes table defaults. Properties on
                // the style's cells still take precedence over them.
                let mut fmt = row_format;
                if exceptions.is_some() {
                    let edges = [r == 0, c == 0, r + 1 == height, c + 1 == width];
                    fmt.borders = fmt.borders.for_cell(TableBorders::default(), edges);
                }
                let mut header_bottom = None;
                let mut active = 0;
                for &(region, mut layer) in &style.layers {
                    let Some(edges) = horizontal.edges(vertical, region) else {
                        continue;
                    };
                    active |= 1 << region;
                    // Word repeats the bottom edge on each header row.
                    // The cell model uses the inside line within a region.
                    if !edges[2] && matches!(ORDER[region], "firstRow" | "nwCell" | "neCell") {
                        header_bottom = layer.borders.bottom.or(header_bottom);
                    }
                    if layer.lost {
                        whole |= region == 0;
                        conditional |= region != 0;
                    }
                    layer.borders = layer.borders.for_cell(TableBorders::default(), edges);
                    fmt.overlay(&layer);
                }
                if fmt.text != Text::default() {
                    conditional |= !self.table_text.apply(
                        &mut cell.blocks,
                        &self.model.styles,
                        table.style,
                        (active, fmt.text),
                        &mut last,
                    );
                }
                let direct = &mut cell.props;
                if let Some(bottom) = header_bottom
                    && direct.borders.bottom.is_none()
                {
                    let written = fmt
                        .borders
                        .bottom
                        .or(table.borders.inside_horizontal)
                        .or(style.inside_horizontal);
                    conditional |= written != Some(bottom)
                        && !(written.is_none()
                            && bottom.style == crate::compose::BorderStyle::None);
                }
                direct.borders = direct.borders.over(fmt.borders);
                direct.margins = direct.margins.over(fmt.margins);
                direct.vertical_align = direct.vertical_align.or(fmt.align);
                // An automatic fill can cancel a parent layer without
                // requiring a cell record in the target.
                if direct.shading.is_none() {
                    direct.shading = fmt
                        .fill
                        .filter(|s| s.pattern != ShadingPattern(0) || s.fill.is_some());
                }
            }
        }
        if whole {
            self.ids
                .unread
                .note(Aspect::Tables, "table style cell and row formatting");
        }
        if conditional {
            self.conditional_tables = self.conditional_tables.saturating_add(1);
        }
    }
}

/// A solid foreground and a clear background can paint the same flat colour.
/// Keep both colours for patterns that actually use them.
fn uniform(mut fill: Shading) -> Shading {
    match fill.pattern {
        ShadingPattern(1) => {
            fill.fill = fill.color.take();
            fill.pattern = ShadingPattern(0);
        },
        ShadingPattern(0) => fill.color = None,
        ShadingPattern::NIL => fill.pattern = ShadingPattern(0),
        _ => {},
    }
    fill
}

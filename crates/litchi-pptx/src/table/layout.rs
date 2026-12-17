//! Single-pass projection of a table's directly authored layout and interior strokes.

use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{NamespaceResolver, ResolveResult};
use quick_xml::reader::NsReader;

use super::border::{Stroke, StrokeNode};
use super::shape::{grid_coordinate, invalid, is_drawingml};
use super::{CellBorder, CellEdge, Properties, decoded_attribute};
use crate::Result;

/// Local table geometry, formatting switches, and uniform interior dividers.
#[derive(Debug, Default)]
#[non_exhaustive]
pub struct Layout {
    /// Number of direct table rows.
    pub rows: usize,
    /// Number of direct cells in the first row.
    pub first_row_cells: usize,
    /// Direct grid column widths in EMU. Empty if any width is absent or invalid.
    pub widths: Vec<i64>,
    /// Common height of all rows, when explicitly present and uniform.
    pub uniform_height: Option<i64>,
    /// Horizontal and vertical dividers, when uniform on both facing edges.
    pub inner_borders: [Option<CellBorder>; 2],
    /// Individually readable first row, first column, last row, last column,
    /// banded row and banded column switches. Unusable switches are absent.
    pub switches: [Option<bool>; 6],
    /// The style identifier, including when a switch is malformed.
    pub style_id: Option<String>,
    /// The complete style properties when all switches are readable.
    pub properties: Option<Properties>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Node {
    Table,
    Properties,
    StyleId,
    Grid,
    Column,
    Row,
    Cell,
    CellProperties,
    Stroke(StrokeNode),
    Other,
}

/// Outer None means no observations. Inner None means absent or mixed.
fn include<T: Copy + Eq>(uniform: &mut Option<Option<T>>, sample: Option<T>) {
    match uniform {
        None => *uniform = Some(sample),
        Some(first) if *first != sample => *first = None,
        Some(_) => {},
    }
}

#[derive(Default)]
struct Projection {
    layout: Layout,
    display: bool,
    seen_properties: bool,
    seen_grid: bool,
    incomplete_widths: bool,
    style: String,
    heights: Option<Option<i64>>,
    row_cells: usize,
    ragged: bool,
    pending_bottom: Option<Option<CellBorder>>,
    pending_right: Option<Option<CellBorder>>,
    dividers: [Option<Option<CellBorder>>; 2],
    cell: [Option<CellBorder>; 4],
    line: Option<(CellEdge, Stroke)>,
}

/// A display-only scalar can be absent even when an edit requires a
/// well-formed value. Keep this distinction out of the XML traversal.
fn optional<T>(display: bool, read: Result<Option<T>>) -> Result<Option<T>> {
    match read {
        Err(_) if display => Ok(None),
        value => value,
    }
}

impl Projection {
    fn start(&mut self, parent: Option<Node>, tag: &BytesStart<'_>) -> Result<Node> {
        use Node::*;
        let local = tag.local_name();
        Ok(match (parent, local.as_ref()) {
            (None, b"tbl") => Table,
            (Some(Table), b"tblPr") => {
                if self.seen_properties {
                    return Err(invalid("table has multiple tblPr elements"));
                }
                self.seen_properties = true;
                self.layout.switches = if self.display {
                    super::shape::display_switches(tag)?
                } else {
                    super::shape::switches(tag)?
                };
                self.layout.properties =
                    super::shape::properties_from_switches(self.layout.switches);
                Properties
            },
            (Some(Properties), b"tableStyleId") => {
                self.style.clear();
                StyleId
            },
            (Some(Table), b"tblGrid") => {
                if self.seen_grid && self.display {
                    self.layout.widths.clear();
                    self.incomplete_widths = true;
                    return Ok(Other);
                }
                if self.seen_grid {
                    return Err(invalid("table has multiple direct grids"));
                }
                self.seen_grid = true;
                Grid
            },
            (Some(Grid), b"gridCol") => {
                // Keep the vector positional. Never shift later columns into
                // the slot of an absent or malformed width.
                match optional(self.display, decoded_attribute(tag, b"w", grid_coordinate))? {
                    Some(Ok(width)) if !self.incomplete_widths => self.layout.widths.push(width),
                    Some(Ok(_)) => {},
                    _ => {
                        self.layout.widths.clear();
                        self.incomplete_widths = true;
                    },
                }
                Column
            },
            (Some(Table), b"tr") => {
                if let Some(bottom) = self.pending_bottom.take() {
                    include(&mut self.dividers[0], bottom);
                }
                self.pending_right = None;
                self.row_cells = 0;
                self.layout.rows += 1;
                if self.layout.rows > super::shape::MAX_ROWS {
                    return Err(super::shape::limit(
                        crate::error::CodecLimitKind::TableRows,
                        self.layout.rows,
                        super::shape::MAX_ROWS,
                    ));
                }
                let height = optional(self.display, decoded_attribute(tag, b"h", grid_coordinate))?
                    .and_then(Result::ok);
                include(&mut self.heights, height);
                Row
            },
            (Some(Row), b"tc") => {
                self.cell = [None; 4];
                Cell
            },
            (Some(Cell), b"tcPr") => CellProperties,
            (Some(CellProperties), name) => {
                if let Some(edge) = CellEdge::from_local(name).filter(|e| (*e as usize) < 4) {
                    self.line = optional(
                        self.display,
                        super::border::Stroke::start(tag).map(|s| Some((edge, s))),
                    )?;
                    Stroke(StrokeNode::Line)
                } else {
                    Other
                }
            },
            (Some(Stroke(parent)), _) => {
                if let Some((_, line)) = &mut self.line {
                    if let Some(child) = optional(self.display, line.child(parent, tag).map(Some))?
                    {
                        Stroke(child)
                    } else {
                        self.line = None;
                        Other
                    }
                } else {
                    Other
                }
            },
            _ => Other,
        })
    }

    fn end(&mut self, node: Node) -> Result<()> {
        match node {
            Node::StyleId => {
                let s = self.style.trim();
                if s.is_empty() {
                    return Ok(());
                }
                self.layout.style_id = Some(s.to_owned());
                if let Some(properties) = &mut self.layout.properties {
                    properties.style_id = Some(s.to_owned());
                }
            },
            Node::Stroke(StrokeNode::Line) => {
                if let Some((edge, line)) = self.line.take() {
                    self.cell[edge as usize] = line.value();
                }
            },
            Node::Cell => {
                let [left, right, top, bottom] = self.cell;
                if let Some(previous) = self.pending_right {
                    include(&mut self.dividers[1], previous);
                    include(&mut self.dividers[1], left);
                }
                self.pending_right = Some(right);
                if self.layout.rows > 1 {
                    include(&mut self.dividers[0], top);
                }
                include(&mut self.pending_bottom, bottom);
                self.row_cells += 1;
                if self.row_cells > super::shape::MAX_CELLS {
                    return Err(super::shape::limit(
                        crate::error::CodecLimitKind::TableCells,
                        self.row_cells,
                        super::shape::MAX_CELLS,
                    ));
                }
            },
            Node::Row if self.layout.rows == 1 => self.layout.first_row_cells = self.row_cells,
            Node::Row if self.layout.first_row_cells != self.row_cells => self.ragged = true,
            _ => {},
        }
        Ok(())
    }
}

pub(super) fn read(xml: &[u8], scope: Option<NamespaceResolver>, display: bool) -> Result<Layout> {
    let mut reader = NsReader::from_reader(xml);
    let fragment = scope.is_none();
    if let Some(scope) = scope {
        *reader.resolver_mut() = scope;
    }
    let mut root_prefix = None;
    let mut stack = Vec::new();
    let mut p = Projection {
        display,
        ..Projection::default()
    };
    loop {
        let (ns, event) = reader.read_resolved_event()?;
        let empty = matches!(event, Event::Empty(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                if stack.is_empty() && !matches!(ns, ResolveResult::Bound(_)) {
                    root_prefix = Some(tag.name().prefix().map(|p| p.into_inner().to_vec()));
                }
                let node = if is_drawingml(
                    &ns,
                    tag.name(),
                    tag.local_name().as_ref(),
                    &root_prefix,
                    fragment,
                ) {
                    p.start(stack.last().copied(), &tag)?
                } else {
                    Node::Other
                };
                if empty {
                    p.end(node)?;
                } else if matches!(node, Node::Other | Node::Stroke(StrokeNode::Other)) {
                    // The table view has already admitted the complete XML. Text bodies,
                    // extension payloads and unrelated formatting cannot supply grid facts.
                    reader.read_to_end(tag.name())?;
                } else {
                    stack.push(node);
                }
            },
            Event::End(_) => p.end(
                stack
                    .pop()
                    .ok_or_else(|| invalid("unexpected end of table"))?,
            )?,
            event @ (Event::Text(_) | Event::CData(_) | Event::GeneralRef(_))
                if stack.last() == Some(&Node::StyleId) =>
            {
                super::shape::append_style_text(&mut p.style, event)?
            },
            Event::Eof => break,
            _ => {},
        }
    }
    p.layout.uniform_height = p.heights.flatten();
    if !p.ragged {
        p.layout.inner_borders = p.dividers.map(Option::flatten);
    }
    Ok(p.layout)
}

//! Typed table capabilities.

pub(crate) mod border;
mod layout;
mod merge;
pub use border::{CellBorder, CellEdge};
pub use layout::Layout;

/// Lexical table-column edits.
pub(crate) mod columns;
/// Borrowed tables embedded in slide graphic frames.
pub mod shape;

pub use shape::{Cell, CellProperties, CellTextIndex, Properties, Row, Table};

pub mod style;

/// The direction of a table reorder.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[doc(hidden)]
pub enum Axis {
    Row,
    Column,
}

/// The seed-text keys of a new row.
#[doc(hidden)]
pub static ROW_CELL_KEYS: [&str; 20] = [
    "c1", "c2", "c3", "c4", "c5", "c6", "c7", "c8", "c9", "c10", "c11", "c12", "c13", "c14", "c15",
    "c16", "c17", "c18", "c19", "c20",
];

/// Structural positions inside the selected graphic frame or a borrowed table/row.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum GridNode {
    Frame,
    Graphic,
    Data,
    Table,
    Properties,
    Grid,
    Column,
    Row,
    Cell,
    Transform,
    Extent,
    Other,
}
impl GridNode {
    pub(super) fn child(parent: Option<Self>, local: &[u8], dml: bool, pml: bool) -> Self {
        use GridNode::*;
        match (parent, local) {
            (None, b"graphicFrame") if pml => Frame,
            (Some(Frame), b"graphic") if dml => Graphic,
            (Some(Graphic), b"graphicData") if dml => Data,
            (None | Some(Frame | Data), b"tbl") if dml => Table,
            (Some(Table), b"tblPr") if dml => Properties,
            (Some(Table), b"tblGrid") if dml => Grid,
            (Some(Grid), b"gridCol") if dml => Column,
            (None | Some(Table), b"tr") if dml => Row,
            (Some(Row), b"tc") if dml => Cell,
            (Some(Frame), b"xfrm") if pml => Transform,
            (Some(Transform), b"ext") if dml => Extent,
            _ => Other,
        }
    }
}

/// Semantic merge attributes shared by table edit admission and grid surgery.
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) struct Merge {
    pub(crate) grid_span: u32,
    pub(crate) row_span: u32,
    pub(crate) h_merge: bool,
    pub(crate) v_merge: bool,
}

fn unknown_merge() -> crate::Error {
    crate::Error::refused(
        litchi_core::edit::RefusalKind::UnsupportedTarget,
        "table_edit",
        "the edit needs unambiguous table cell merge information",
    )
}

impl Merge {
    pub(crate) fn read(tag: &quick_xml::events::BytesStart<'_>) -> crate::Result<Self> {
        Self::for_cell(tag, true)
    }

    pub(crate) fn for_cell(
        tag: &quick_xml::events::BytesStart<'_>,
        check_spans: bool,
    ) -> crate::Result<Self> {
        use litchi_ooxml_common::xml::unqualified_attribute_value as attribute;
        let span = |name| -> crate::Result<u32> {
            if !check_spans {
                return Ok(1);
            }
            match attribute(tag, name, tag.decoder())? {
                None => Ok(1),
                Some(v) => v.trim().parse().map_err(|_| unknown_merge()),
            }
        };
        let flag = |name| -> crate::Result<bool> {
            let value = attribute(tag, name, tag.decoder())?;
            value
                .as_deref()
                .map(|v| litchi_drawingml::text::parse_bool(v).map_err(|_| unknown_merge()))
                .transpose()
                .map(Option::unwrap_or_default)
        };
        Ok(Self {
            grid_span: span(b"gridSpan")?,
            row_span: span(b"rowSpan")?,
            h_merge: flag(b"hMerge")?,
            v_merge: flag(b"vMerge")?,
        })
    }
}

/// Project a decoded, unqualified XML attribute without allocating a second
/// string for the common unescaped case.
pub(super) fn decoded_attribute<T>(
    tag: &quick_xml::events::BytesStart<'_>,
    name: &[u8],
    parse: impl FnOnce(&str) -> T,
) -> crate::Result<Option<T>> {
    let value = litchi_ooxml_common::xml::unqualified_attribute_value(tag, name, tag.decoder())?;
    Ok(value.map(|s| parse(s.trim())))
}

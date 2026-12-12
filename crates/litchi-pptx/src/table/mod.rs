//! Typed table capabilities.

pub(crate) mod border;
mod layout;
pub use border::{CellBorder, CellEdge};
pub use layout::Layout;

/// Lexical table-column edits.
pub(crate) mod columns;
/// Borrowed tables embedded in slide graphic frames.
pub mod shape;

pub use shape::{Cell, CellProperties, CellTextIndex, Properties, Row, Table};

pub mod style;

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
        use litchi_drawingml::lexical::attribute;
        let span = |name| -> crate::Result<u32> {
            if !check_spans {
                return Ok(1);
            }
            match attribute(tag, name, tag.decoder())? {
                None => Ok(1),
                Some(v) => litchi_drawingml::lexical::integer(&v).map_err(|_| unknown_merge()),
            }
        };
        let flag = |name| -> crate::Result<bool> {
            let value = attribute(tag, name, tag.decoder())?;
            value
                .as_deref()
                .map(|v| litchi_drawingml::lexical::boolean(v).ok_or_else(|| unknown_merge()))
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
    let attr = tag
        .try_get_attribute(name)
        .map_err(|e| crate::Error::Xml(e.to_string()))?;
    attr.map(|v| {
        let value =
            litchi_drawingml::lexical::decode(tag.local_name().as_ref(), &v, tag.decoder())?;
        Ok(parse(&value))
    })
    .transpose()
}

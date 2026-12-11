//! Typed table capabilities.

mod border;
pub use border::{CellBorder, CellEdge};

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

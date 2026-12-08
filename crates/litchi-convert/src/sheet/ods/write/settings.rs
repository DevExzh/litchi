use crate::shared::odf::xml::escaped;
use crate::sheet::model::{Pane, Workbook};
use std::fmt::{Display, Write as _};

fn item(out: &mut String, name: &str, ty: &str, value: impl Display) {
    let _ = write!(
        out,
        r#"<config:config-item config:name="{name}" config:type="{ty}">{value}</config:config-item>"#
    );
}

pub(super) fn settings(book: &Workbook) -> String {
    let mut out = String::from(concat!(
        r#"<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings>"#,
        r#"<config:config-item-set config:name="ooo:view-settings" xmlns:ooo="http://openoffice.org/2004/office"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>"#
    ));
    if let Some(sheet) = book.sheets.get(book.active_sheet) {
        item(&mut out, "ActiveTable", "string", escaped(&sheet.name));
    }
    out.push_str(r#"<config:config-item-map-named config:name="Tables">"#);
    for sheet in &book.sheets {
        let _ = write!(
            out,
            r#"<config:config-item-map-entry config:name="{}">"#,
            escaped(&sheet.name)
        );
        let v = &sheet.view;
        if let Some((r, c)) = v.active_cell {
            item(&mut out, "CursorPositionX", "int", c);
            item(&mut out, "CursorPositionY", "int", r);
        }
        if let Some(Pane::Frozen {
            rows,
            columns,
            top_row,
            left_column,
        }) = v.pane
        {
            item(
                &mut out,
                "HorizontalSplitMode",
                "short",
                if columns == 0 { 0 } else { 2 },
            );
            item(
                &mut out,
                "VerticalSplitMode",
                "short",
                if rows == 0 { 0 } else { 2 },
            );
            item(&mut out, "HorizontalSplitPosition", "int", columns);
            item(&mut out, "VerticalSplitPosition", "int", rows);
            item(&mut out, "PositionRight", "int", left_column);
            item(&mut out, "PositionBottom", "int", top_row);
        }
        item(&mut out, "PositionLeft", "int", v.left_column);
        item(&mut out, "PositionTop", "int", v.top_row);
        if let Some(zoom) = v.zoom {
            item(&mut out, "ZoomValue", "int", zoom);
        }
        item(&mut out, "ShowGrid", "boolean", v.gridlines);
        out.push_str("</config:config-item-map-entry>");
    }
    out.push_str("</config:config-item-map-named></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>");
    out
}

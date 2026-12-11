//! Per-sheet view settings in LibreOffice's ODF configuration map.

use super::*;
use std::collections::HashMap;

pub(super) fn read(
    doc: &crate::shared::odf::read::Document<'_>,
    book: &mut Workbook,
    rec: &mut Recorder<'_>,
) -> Result<()> {
    let Some(views) = doc.descendants().find(|n| {
        n.has_tag_name((CONFIGNS, "config-item-map-indexed"))
            && n.attribute((CONFIGNS, "name")) == Some("Views")
    }) else {
        return Ok(());
    };
    views.consumed();
    let Some(view) = child(views, CONFIGNS, "config-item-map-entry") else {
        return Ok(());
    };
    if let Some(active) = view
        .children()
        .find(|n| n.attribute((CONFIGNS, "name")) == Some("ActiveTable"))
        .and_then(|n| n.consumed().text())
        .and_then(|s| book.sheets.iter().position(|t| t.name == s))
    {
        book.active_sheet = active;
    }
    let Some(tabs) = view.children().find(|n| {
        n.has_tag_name((CONFIGNS, "config-item-map-named"))
            && n.attribute((CONFIGNS, "name")) == Some("Tables")
    }) else {
        return Ok(());
    };
    tabs.consumed();
    for tab in tabs.children().filter(Node::is_element) {
        let Some((index, s)) = book
            .sheets
            .iter_mut()
            .enumerate()
            .find(|(_, s)| Some(s.name.as_str()) == tab.attribute((CONFIGNS, "name")))
        else {
            continue;
        };
        tab.consumed();
        let fields: HashMap<_, _> = tab
            .children()
            .filter_map(|n| {
                if !n.has_tag_name((CONFIGNS, "config-item")) {
                    return None;
                }
                let key = n.raw.attribute((CONFIGNS, "name"))?;
                if !matches!(
                    key,
                    "HorizontalSplitMode"
                        | "VerticalSplitMode"
                        | "HorizontalSplitPosition"
                        | "VerticalSplitPosition"
                        | "PositionBottom"
                        | "PositionRight"
                        | "PositionTop"
                        | "PositionLeft"
                        | "CursorPositionX"
                        | "CursorPositionY"
                        | "ZoomValue"
                        | "ShowGrid"
                ) {
                    return None;
                }
                n.attribute((CONFIGNS, "name"));
                Some((key, n.consumed().text()?))
            })
            .collect();
        let number = |key| {
            fields
                .get(key)
                .and_then(|v| v.parse::<u32>().ok())
                .unwrap_or(0)
        };
        let (h, v) = (number("HorizontalSplitMode"), number("VerticalSplitMode"));
        let (columns, rows) = (
            number("HorizontalSplitPosition"),
            number("VerticalSplitPosition"),
        );
        if h == 2 || v == 2 {
            s.view.pane = Some(Pane::Frozen {
                rows: if v == 2 { rows } else { 0 },
                columns: if h == 2 { columns } else { 0 },
                top_row: number("PositionBottom"),
                left_column: number("PositionRight"),
            });
        }
        if h == 1 || v == 1 {
            rec.dropped(
                Category::SheetViews,
                Location::Sheet { sheet: index },
                Reason::NotYetSupported,
            )?;
        }
        s.view.top_row = number("PositionTop");
        s.view.left_column = number("PositionLeft");
        if fields.contains_key("CursorPositionX") || fields.contains_key("CursorPositionY") {
            s.view.active_cell = Some((number("CursorPositionY"), number("CursorPositionX")));
        }
        s.view.zoom = u16::try_from(number("ZoomValue")).ok().filter(|v| *v > 0);
        s.view.gridlines = fields.get("ShowGrid") != Some(&"false");
        s.view.selected = index == book.active_sheet;
    }
    Ok(())
}

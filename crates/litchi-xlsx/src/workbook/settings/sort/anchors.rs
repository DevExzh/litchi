//! Retarget cell-bound objects without changing their shape or image data.
use super::{Order, Staged, Worksheet, attribute, splice};
use crate::{
    Package, Result,
    part_edit::{WorksheetLayout, exclusively_owned_drawing},
};
use litchi_opc::PackURI;
use litchi_spreadsheet_drawing::objects::{self, Placement};
use std::ops::Range;

type Edits = Vec<(Range<usize>, String)>;

impl Order {
    pub(super) fn drawings(
        &self,
        package: &Package,
        staged: &mut Staged,
        sheet: &Worksheet,
        owner: &PackURI,
        selection: Option<crate::Rect>,
    ) -> Result<bool> {
        let Some(name) = objects::drawing_of(staged.opc().get_part(owner)?.rels())? else {
            return Ok(false);
        };
        let xml = staged.blob(&name)?;
        let mut edits = Edits::new();
        let mut skipped = false;
        for object in package.drawing_elements(sheet.position())? {
            let checkpoint = edits.len();
            if self
                .anchor(sheet, xml, &object, &mut edits, selection)
                .is_none()
            {
                // Neither end of an unmovable anchor may change.
                edits.truncate(checkpoint);
                skipped = true;
            }
        }
        if !edits.is_empty() {
            if !exclusively_owned_drawing(staged.opc(), owner, &name)? {
                return Ok(true);
            }
            staged.replace_blob(&name, splice(xml, edits)?)?;
        }
        Ok(skipped)
    }

    fn anchor(
        &self,
        sheet: &Worksheet,
        xml: &[u8],
        object: &crate::drawing::edit::Element,
        edits: &mut Edits,
        selection: Option<crate::Rect>,
    ) -> Option<()> {
        let placement = object.placement?;
        let from = match placement {
            Placement::Absolute { .. } => return Some(()),
            Placement::OneCell { from, .. } | Placement::TwoCell { from, .. } => from,
            _ => return None,
        };
        // A drawing can be the only content in a column beyond the last
        // stored cell. A sheet sort carries it with the rest of its record.
        let at = crate::Address::at(from.row, from.col).ok()?;
        if !(self.area.start().row().get()..self.area.end().0).contains(&from.row)
            || selection.is_some_and(|range| !range.contains(at))
        {
            return Some(());
        }
        let (span, _) = object.anchor(xml).ok()?;
        let body = &xml[span.clone()];
        match &body[attribute(body, b"editAs").ok()?] {
            b"absolute" => return Some(()),
            b"" | b"oneCell" | b"twoCell" => {},
            _ => return None,
        }
        let dest = self.destination(from.row);
        let layout = WorksheetLayout::scan(body).ok()?;
        let mut marker = |key: &str, old: u32, new: u32| -> Option<()> {
            let part = layout.child(key)?.span.clone();
            let marker = &body[part.clone()];
            let row = WorksheetLayout::scan(marker)
                .ok()?
                .child("row")?
                .span
                .clone();
            let bytes = &marker[row.clone()];
            let start = memchr::memchr(b'>', bytes)? + 1;
            let end = memchr::memrchr(b'<', bytes)?;
            if std::str::from_utf8(bytes.get(start..end)?)
                .ok()?
                .trim()
                .parse::<u32>()
                .ok()?
                != old
            {
                return None;
            }
            let offset = span.start + part.start + row.start;
            edits.push((offset + start..offset + end, new.to_string()));
            Some(())
        };
        match placement {
            Placement::TwoCell { to, .. } => {
                // A lower edge at offset zero of the next row still fits.
                let edge = u32::from(to.row_offset == 0 && to.row > from.row);
                if to.row != from.row + edge || dest + edge >= litchi_sheet::ROWS {
                    return None;
                }
                if dest == from.row {
                    return Some(());
                }
                marker("to", to.row, dest + edge)?;
            },
            Placement::OneCell { cy, .. } => {
                if dest == from.row {
                    return Some(());
                }
                let height = sheet
                    .row(from.row)
                    .ok()?
                    .height()
                    .map(|h| h.get())
                    .or_else(|| sheet.defaults().ok().flatten().map(|d| d.height().get()))
                    .unwrap_or(15.0);
                if cy <= 0
                    || from.row_offset < 0
                    || from.row_offset.checked_add(cy)? as f64 > height * 12700.0
                {
                    return None;
                }
            },
            _ => return None,
        }
        marker("from", from.row, dest)
    }
}

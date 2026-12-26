//! Move the far edge by the same number of cells as the anchor. Moving the
//! enclosing cell already moves the start, including its original offsets.
use super::{Change, Grid, Result, Splice, database, invalid, put, sf};
use sf::{DRAW, attribute, invalid_error, is_element};
use std::collections::BTreeMap;

impl Grid<'_> {
    pub(super) fn picture(
        &self,
        i: usize,
        change: Change<'_>,
        selected: bool,
        positions: &mut Option<BTreeMap<usize, (u32, u32)>>,
        edits: &mut Vec<Splice>,
    ) -> Result<bool> {
        let s = &self.spans[i];
        let mut picture = false;
        for child in self.spans[i + 1..].iter().take_while(|c| c.start < s.end) {
            if is_element(child, DRAW, "image") {
                picture = true;
            } else if !is_element(child, sf::SVG, "title") && !is_element(child, sf::SVG, "desc") {
                return Ok(false);
            }
        }
        if !picture || !selected || matches!(change, Change::Reorder) {
            return Ok(picture);
        }
        let key = "table:end-cell-address";
        let Some(old) = attribute(self.xml, s, key.as_bytes())? else {
            return Ok(true);
        };
        let Some((owner, (mut r, mut c, ..))) = sf::parse_address(&old) else {
            return invalid("invalid end cell of a picture");
        };
        if owner.as_ref().is_some_and(|name| !self.is_sheet(name)) {
            return invalid("the picture ends on another sheet");
        }
        let sheet = match change {
            Change::Copy(name) | Change::Rename(name) => name,
            _ => {
                if positions.is_none() {
                    *positions = Some(sf::cell_positions(self.xml, self.spans, self.table)?);
                }
                let &(y, x) = s
                    .parent
                    .and_then(|p| positions.as_ref()?.get(&p))
                    .ok_or_else(|| invalid_error("missing picture anchor cell"))?;
                let (first, end, max) = if change.rows() == Some(true) {
                    (y, &mut r, sf::MAX_ROWS)
                } else {
                    (x, &mut c, sf::MAX_COLUMNS)
                };
                let Some((new, _)) = change.range(first, first) else {
                    return Ok(true);
                };
                if new == first {
                    return Ok(true);
                }
                *end = end
                    .checked_sub(first)
                    .and_then(|n| n.checked_add(new))
                    .filter(|n| *n < max)
                    .ok_or_else(|| invalid_error("the picture extends past the worksheet"))?;
                self.sheet
            },
        };
        let tag = database::replace(
            &self.xml[s.start..s.tag_end],
            key,
            &sf::address(sheet, (r, c, r, c)),
        )?;
        put(edits, s.start..s.tag_end, tag);
        Ok(true)
    }

    // The copy's name has already been replaced. Offsets relative to its
    // end are unchanged. Only the copy gets its frame edits.
    pub(in crate::advanced) fn copy_anchors(
        &self,
        edits: &mut Vec<Splice>,
        copy: &mut Vec<u8>,
    ) -> Result<()> {
        let sheet = &self.spans[self.table];
        let mut cursor = 0;
        let mut result = Vec::new();
        for (range, tag) in edits
            .iter()
            .filter(|(r, _)| r.start > sheet.start && r.end <= sheet.end)
        {
            let first = copy
                .len()
                .checked_sub(sheet.end - range.start)
                .ok_or_else(|| invalid_error("invalid picture position in copied sheet"))?;
            result.extend_from_slice(&copy[cursor..first]);
            result.extend_from_slice(tag);
            cursor = first + range.len();
        }
        if cursor != 0 {
            result.extend_from_slice(&copy[cursor..]);
            *copy = result;
            edits.retain(|(r, _)| r.start <= sheet.start || r.end > sheet.end);
        }
        Ok(())
    }

    pub(super) fn release_images(&self, bytes: Vec<u8>) -> Result<Vec<u8>> {
        let sheet = &self.spans[self.table];
        let mut images = Vec::new();
        for s in self.spans[self.table + 1..]
            .iter()
            .take_while(|s| s.start < sheet.end)
        {
            if is_element(s, DRAW, "image")
                && let Some(path) = attribute(self.xml, s, b"xlink:href")?
            {
                images.push(path);
            }
        }
        litchi_odf_common::package::edit::prune_pictures(bytes, &images)
    }
}

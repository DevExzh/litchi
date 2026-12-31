//! The enclosing cell carries the start. An edit between the markers
//! changes the span, while moving the start cell carries the whole frame.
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
        match s.local.as_str() {
            "frame" if sf::drawing::picture_frame(self.spans, i) => {},
            "frame" => {
                if !self.chart_frame(i, change, selected, edits)? {
                    return Ok(false);
                }
                let Some(rows) = change.rows() else {
                    return Ok(true);
                };
                if selected
                    && let Some(cell) = s
                        .parent
                        .filter(|&p| is_element(&self.spans[p], sf::TABLE, "table-cell"))
                {
                    let (r, c) = self.cell_position(cell, positions)?;
                    let at = if rows { r } else { c };
                    if change.range(at, at).is_none() {
                        return invalid(
                            "the chart is anchored on the removed line. Move the chart first",
                        );
                    }
                }
            },
            "custom-shape" | "rect" | "ellipse" => {
                // A shape with its own embedded object or link must not
                // bypass the structural dependency checks.
                if self.spans[i + 1..]
                    .iter()
                    .take_while(|child| child.start < s.end)
                    .any(|child| {
                        !matches!(
                            (child.namespace.as_deref(), child.local.as_str()),
                            (Some(sf::TEXT), "p" | "span" | "s" | "tab" | "line-break")
                                | (Some(DRAW), "enhanced-geometry" | "equation" | "handle")
                                | (Some(sf::SVG), "title" | "desc")
                        )
                    })
                {
                    return Ok(false);
                }
            },
            _ => return Ok(false),
        }
        if !selected || matches!(change, Change::Reorder) {
            return Ok(true);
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
        let mut tag = self.xml[s.start..s.tag_end].to_owned();
        let sheet = match change {
            Change::Copy(name) | Change::Rename(name) => name,
            _ => {
                if positions.is_none() {
                    *positions = Some(sf::cell_positions(self.xml, self.spans, self.table)?);
                }
                let mut parent = s.parent;
                while let Some(p) =
                    parent.filter(|&p| self.spans[p].namespace.as_deref() == Some(DRAW))
                {
                    parent = self.spans[p].parent;
                }
                let &(y, x) = parent
                    .and_then(|p| positions.as_ref()?.get(&p))
                    .ok_or_else(|| invalid_error("missing picture anchor cell"))?;
                let (first, end, max, dim, unit) = if change.rows() == Some(true) {
                    (
                        y,
                        &mut r,
                        sf::MAX_ROWS,
                        "svg:height",
                        sf::drawing::EXCEL_GRID_CM[1],
                    )
                } else {
                    (
                        x,
                        &mut c,
                        sf::MAX_COLUMNS,
                        "svg:width",
                        sf::drawing::EXCEL_GRID_CM[0],
                    )
                };
                let Some((new, _)) = change.range(first, first) else {
                    return Ok(true);
                };
                let old_span = end.saturating_sub(first);
                let mut span = old_span;
                if old_span > 0
                    && !matches!(change,Change::Line{action:super::Action::Move{from,..},..} if from==first)
                {
                    let (a, b) = change
                        .range(first, *end - 1)
                        .ok_or_else(|| invalid_error("invalid picture range"))?;
                    span = b - a + 1;
                }
                if first == new && old_span == span {
                    return Ok(true);
                }
                *end = new
                    .checked_add(span)
                    .filter(|n| *n < max)
                    .ok_or_else(|| invalid_error("the picture extends past the worksheet"))?;
                if old_span != span
                    && let Some(size) = attribute(self.xml, s, dim.as_bytes())?
                        .as_deref()
                        .and_then(sf::length_cm)
                {
                    let size = size + (f64::from(span) - f64::from(old_span)) * unit;
                    if size <= 0. {
                        return invalid("the edit would collapse the picture");
                    }
                    tag = database::replace(&tag, dim, &sf::cm(size))?;
                }
                self.sheet
            },
        };
        let tag = database::replace(&tag, key, &sf::address(sheet, (r, c, r, c)))?;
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
        if !self.package.standard_drawing_prefixes() {
            return Ok(bytes);
        }
        let mut images = Vec::new();
        for (_, s) in sf::drawing::descendants(self.spans, self.table) {
            if is_element(s, DRAW, "image")
                && let Some(path) = attribute(self.xml, s, b"xlink:href")?
            {
                images.push(path);
            }
        }
        litchi_odf_common::package::edit::prune_pictures(bytes, &images)
    }
}

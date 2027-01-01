//! Table grid columns and rows of a slide graphic frame.
//!
//! [`Edit::set_table_column_width`], [`Edit::insert_table_column`] and
//! [`Edit::remove_table_column`] change one column of a table: its
//! `a:gridCol` and the cell at its position in every row;
//! [`Edit::insert_table_row`] and [`Edit::remove_table_row`] change one
//! `a:tr`. The frame's extent follows the sum of the column widths or row
//! heights, as OfficeCLI keeps it; merged cells stay consistent where that
//! is safe.

use litchi_core::Position;

use super::picture::unqualified_attribute;
use super::{Edit, invalid};
use crate::Result;
use crate::table::Properties;
use crate::table::columns::Change;

/// The `a:tblPr` style switches, by attribute name and accessor.
const SWITCHES: [(&str, fn(&Properties) -> bool); 6] = [
    ("firstRow", |properties| properties.first_row),
    ("firstCol", |properties| properties.first_col),
    ("lastRow", |properties| properties.last_row),
    ("lastCol", |properties| properties.last_col),
    ("bandRow", |properties| properties.band_row),
    ("bandCol", |properties| properties.band_col),
];

impl Edit {
    /// Set the width, in EMU, of the column at a zero-based position of the
    /// table frame at a depth-first shape position of a slide. Returns
    /// whether the slide changed; an equal width is an exact no-op.
    ///
    /// ```
    /// use litchi_core::Position;
    /// let source = litchi_pptx::Package::new()?;
    /// let mut edit = source.edit()?;
    /// let slide = edit.insert_slide(Position::new(0), "Blank")?;
    /// let cells = vec![vec!["a".to_owned(), "b".to_owned()]];
    /// edit.add_table(slide.name(), &cells, (0, 0, 1_828_800, 914_400))?;
    /// assert!(edit.set_table_column_width(0_usize, 0_usize, Position::new(1), 1_371_600)?);
    /// let package = edit.commit()?.into_package();
    /// # Ok::<(), litchi_pptx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide, shape or column, a shape that
    /// is not a table, a width out of range, or markup-compatibility content.
    pub fn set_table_column_width<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        column: Position,
        width: i64,
    ) -> Result<bool> {
        self.change_table_columns(
            slide.into(),
            shape.into(),
            Change::Width {
                column: column.get(),
                width,
            },
        )
    }

    /// Resize all table grid columns in one edit, updating the frame width.
    ///
    /// # Errors
    ///
    /// Returns an error if the widths do not match the grid, any width or
    /// their sum is out of range, or the table cannot be edited.
    pub fn set_table_column_widths<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        widths: &[i64],
    ) -> Result<bool> {
        self.change_table_columns(slide.into(), shape.into(), Change::Widths(widths))
    }

    /// Set one uniform height for every table row and update the frame height.
    ///
    /// # Errors
    ///
    /// Returns an error for a nonpositive height, a total above the DrawingML
    /// extent limit, or a table that cannot be edited.
    pub fn set_table_row_heights<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        height: i64,
    ) -> Result<bool> {
        self.change_table_columns(slide.into(), shape.into(), Change::UniformRowHeight(height))
    }

    /// Set one height in EMU per table row and synchronize the frame height.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing or uneditable table, the wrong number
    /// of heights, nonpositive heights or an out-of-range frame height.
    pub fn set_table_grid_heights(
        &mut self,
        slide: usize,
        shape: usize,
        heights: &[i64],
    ) -> Result<bool> {
        self.change_table_columns(slide.into(), shape.into(), Change::Heights(heights))
    }

    /// Insert a column before a zero-based position (the column count
    /// appends) of a table frame, with a width in EMU (`None`: the average
    /// of the existing columns) and seed text for its new cells.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or shape, a position past the
    /// column count, invalid text, or markup-compatibility content.
    pub fn insert_table_column<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        position: Position,
        width: Option<i64>,
        text: &str,
    ) -> Result<()> {
        self.insert_table_column_located(slide, shape, position, width, text)
            .map(|_| ())
    }

    /// As [`Self::insert_table_column`], returning the inserted element's position
    /// among siblings of its kind at the native splice.
    ///
    /// # Errors
    /// The same admission errors as [`Self::insert_table_column`].
    pub fn insert_table_column_located<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        position: Position,
        width: Option<i64>,
        text: &str,
    ) -> Result<Position> {
        if !litchi_core::xml::is_xml_text(text) {
            return Err(invalid(
                "table cell text contains a character XML cannot carry",
            ));
        }
        self.splice_grid(
            slide.into(),
            shape.into(),
            Change::Insert {
                position: position.get(),
                width,
                text,
            },
        )
        .and_then(|outcome| {
            outcome
                .1
                .ok_or_else(|| invalid("table insertion did not publish its selected slot"))
        })
    }

    /// Remove the column at a zero-based position of a table frame, with
    /// its cell in every row. The last column is kept. A merge across the
    /// column spans one column less; when its first cell goes, the next
    /// cell becomes its first.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide, shape or column, a table with
    /// one column, or markup-compatibility content.
    pub fn remove_table_column<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        column: Position,
    ) -> Result<()> {
        self.change_table_columns(
            slide.into(),
            shape.into(),
            Change::Remove {
                column: column.get(),
            },
        )
        .map(|_| ())
    }

    /// Insert a row before a zero-based position (the row count appends)
    /// of a table frame, with a height in EMU (`None`: the first row's) and
    /// seed text for its cells by column (missing columns are empty). The
    /// row holds one cell per grid column.
    ///
    /// ```
    /// use litchi_core::Position;
    /// let source = litchi_pptx::Package::new()?;
    /// let mut edit = source.edit()?;
    /// let slide = edit.insert_slide(Position::new(0), "Blank")?;
    /// let cells = vec![vec!["a".to_owned(), "b".to_owned()]];
    /// edit.add_table(slide.name(), &cells, (0, 0, 1_828_800, 914_400))?;
    /// edit.insert_table_row(0_usize, 0_usize, Position::new(1), None, &["c", "d"])?;
    /// let package = edit.commit()?.into_package();
    /// # Ok::<(), litchi_pptx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or shape, a position past the
    /// row count, more seed texts than columns, invalid text, or
    /// markup-compatibility content.
    pub fn insert_table_row<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        position: Position,
        height: Option<i64>,
        texts: &[&str],
    ) -> Result<()> {
        self.insert_table_row_located(slide, shape, position, height, texts)
            .map(|_| ())
    }

    /// As [`Self::insert_table_row`], returning the inserted element's position
    /// among siblings of its kind at the native splice.
    ///
    /// # Errors
    /// The same admission errors as [`Self::insert_table_row`].
    pub fn insert_table_row_located<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        position: Position,
        height: Option<i64>,
        texts: &[&str],
    ) -> Result<Position> {
        if !texts.iter().all(|text| litchi_core::xml::is_xml_text(text)) {
            return Err(invalid(
                "table cell text contains a character XML cannot carry",
            ));
        }
        self.splice_grid(
            slide.into(),
            shape.into(),
            Change::InsertRow {
                position: position.get(),
                height,
                texts,
            },
        )
        .and_then(|outcome| {
            outcome
                .1
                .ok_or_else(|| invalid("table insertion did not publish its selected slot"))
        })
    }

    /// Set the height, in EMU, of the row at a zero-based position of a
    /// table frame. Returns whether the slide changed; an equal height is an
    /// exact no-op. The frame's height follows the sum of the row heights.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide, shape or row, a height out of
    /// range, or markup-compatibility content.
    pub fn set_table_row_height<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        row: Position,
        height: i64,
    ) -> Result<bool> {
        self.change_table_columns(
            slide.into(),
            shape.into(),
            Change::RowHeight {
                row: row.get(),
                height,
            },
        )
    }

    /// Remove the row at a zero-based position of a table frame. The last
    /// row is kept. A merge across the row spans one row less; when its
    /// first cell goes, the cells below become its first.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide, shape or row, a table with one
    /// row, a merge whose covered cells are not in place, or
    /// markup-compatibility content.
    pub fn remove_table_row<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        row: Position,
    ) -> Result<()> {
        self.change_table_columns(
            slide.into(),
            shape.into(),
            Change::RemoveRow { row: row.get() },
        )
        .map(|_| ())
    }

    /// Change the style switches (`a:tblPr@firstRow`, `firstCol`,
    /// `lastRow`, `lastCol`, `bandRow`, `bandCol`) of the table frame at a
    /// depth-first shape position of a slide. A switch turned on is written
    /// `"1"`; one turned off loses its attribute (off is the default). A
    /// missing `a:tblPr` is created. Only the changed attributes change; equal
    /// switches are an exact no-op. Returns whether the slide changed.
    ///
    /// ```
    /// let source = litchi_pptx::Package::new()?;
    /// let mut edit = source.edit()?;
    /// let slide = edit.insert_slide(litchi_core::Position::new(0), "Blank")?;
    /// let cells = vec![vec!["a".to_owned(), "b".to_owned()]];
    /// edit.add_table(slide.name(), &cells, (0, 0, 1_828_800, 914_400))?;
    /// assert!(edit.set_table_properties(0_usize, 0_usize, |properties| {
    ///     properties.band_row = false;
    ///     properties.last_col = true;
    /// })?);
    /// let package = edit.commit()?.into_package();
    /// # Ok::<(), litchi_pptx::Error>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error for a missing slide or shape, a shape that is not a
    /// table, an invalid table style GUID, or
    /// markup-compatibility content.
    pub fn set_table_properties<'s, 'k>(
        &mut self,
        slide: impl Into<crate::slide::Selector<'s>>,
        shape: impl Into<crate::shape::Key<'k>>,
        change: impl FnOnce(&mut Properties),
    ) -> Result<bool> {
        let selected = self.drawing_part(slide.into())?;
        let key = shape.into();
        let owner = self.working.get_part(&selected.part_name)?;
        crate::parts::validate_content_type(owner, selected.content_type)?;
        let xml = owner.blob();
        let shape_limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(xml, shape_limits)?;
        let targets = crate::opened::mixed::Targets::new(&scene, xml)?;
        let target_shape = targets.direct(scene.shape(key)?, "set_table_properties")?;
        let crate::shape::Shape::Table(_) = target_shape else {
            return Err(invalid("the selected shape is not a table"));
        };
        let span = target_shape.common().span()?.range(xml.len())?;
        crate::opened::property_guard::table(xml, span.clone(), false)?;
        crate::table::shape::check_table_target(xml, span.clone())?;
        let layout = frame_table(xml, span.clone())?.layout()?;
        // The change callback works on effective flags. Compare only the
        // flags it changes so that invalid siblings keep their exact bytes.
        let [first_row, first_col, last_row, last_col, band_row, band_col] =
            layout.switches.map(Option::unwrap_or_default);
        let base = Properties {
            first_row,
            first_col,
            last_row,
            last_col,
            band_row,
            band_col,
            style_id: layout.style_id,
        };
        let mut target = base.clone();
        change(&mut target);
        if let (Some(old), Some(requested)) = (&base.style_id, &mut target.style_id)
            && old != requested
            && old.eq_ignore_ascii_case(requested)
            && crate::table::style::Id::parse(old).is_ok()
        {
            requested.clone_from(old);
        }
        let style_changed = target.style_id != base.style_id;
        if style_changed
            && let Some(id) = &target.style_id
            && crate::table::style::Id::parse(id).is_err()
        {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::InvalidValue,
                "set_table_properties",
                "a table style reference must be a braced GUID",
            ));
        }
        if target == base {
            return Ok(false);
        }
        let frame = &xml[span.clone()];
        let (table, properties) = frame_table(xml, span.clone())?.style_tags()?;
        let (tag, replacement) = match properties {
            Some(tag) => {
                let mut rewritten = frame[tag.clone()].to_vec();
                for (name, switch) in SWITCHES {
                    if switch(&base) != switch(&target) {
                        rewritten = set_switch(&rewritten, name.as_bytes(), switch(&target))?;
                    }
                }
                (tag, rewritten)
            },
            None => {
                let open = &frame[table.clone()];
                if open.ends_with(b"/>") {
                    return Err(invalid("the table frame's a:tbl is empty"));
                }
                let name_end = open
                    .iter()
                    .position(|byte| byte.is_ascii_whitespace() || matches!(byte, b'>' | b'/'))
                    .unwrap_or(open.len());
                let qualified = &open[1..name_end];
                let prefix = qualified
                    .iter()
                    .position(|byte| *byte == b':')
                    .map_or(&b""[..], |colon| &qualified[..=colon]);
                let mut element = b"<".to_vec();
                element.extend_from_slice(prefix);
                element.extend_from_slice(b"tblPr");
                for (name, switch) in SWITCHES {
                    if switch(&target) {
                        element.push(b' ');
                        element.extend_from_slice(name.as_bytes());
                        element.extend_from_slice(b"=\"1\"");
                    }
                }
                element.extend_from_slice(b"/>");
                (table.end..table.end, element)
            },
        };
        let start = span.start + tag.start;
        let end = span.start + tag.end;
        let mut next = Vec::with_capacity(xml.len() + replacement.len());
        next.extend_from_slice(&xml[..start]);
        next.extend_from_slice(&replacement);
        next.extend_from_slice(&xml[end..]);
        if style_changed {
            let end = span.end - tag.len() + replacement.len();
            let props = frame_table(&next, span.start..end)?
                .properties_span()?
                .ok_or_else(|| invalid("the selected table has no properties"))?;
            let range = span.start + props.start..span.start + props.end;
            let replacement = super::super::text_format::table_style(
                &next[range.clone()],
                target.style_id.as_deref(),
                &crate::table::shape::navigation_scope(&next, range.start)?,
            )?;
            next.splice(range, replacement);
        }
        let staged = crate::shape::Scene::read(&next, shape_limits)?;
        let targets = crate::opened::mixed::Targets::new(&staged, &next)?;
        let after = targets.direct(staged.shape(key)?, "edit_table")?;
        let read = frame_table(&next, after.common().span()?.range(next.len())?)?.layout()?;
        if staged.len() != scene.len()
            || read.style_id != target.style_id
            || SWITCHES
                .iter()
                .zip(read.switches)
                .any(|((_, switch), flag)| {
                    switch(&base) != switch(&target) && flag != Some(switch(&target))
                })
        {
            return Err(invalid("the table property edit did not round-trip"));
        }
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        self.note_scene_read(&selected.part_name);
        Ok(true)
    }

    /// Move a row or column to a final zero-based position in the same table.
    ///
    /// # Errors
    /// The positions must exist and the move must keep each merge intact.
    #[doc(hidden)]
    pub fn move_table_line(
        &mut self,
        slide: usize,
        shape: Position,
        axis: crate::table::Axis,
        from: usize,
        to: usize,
    ) -> Result<bool> {
        self.change_table_columns(
            slide.into(),
            shape.get().into(),
            Change::Move { axis, from, to },
        )
    }

    fn change_table_columns(
        &mut self,
        slide: crate::slide::Selector<'_>,
        key: crate::shape::Key<'_>,
        change: Change<'_>,
    ) -> Result<bool> {
        self.splice_grid(slide, key, change)
            .map(|(changed, _)| changed)
    }

    fn splice_grid(
        &mut self,
        slide: crate::slide::Selector<'_>,
        key: crate::shape::Key<'_>,
        change: Change<'_>,
    ) -> Result<(bool, Option<Position>)> {
        let selected = self.drawing_part(slide)?;
        let owner = self.working.get_part(&selected.part_name)?;
        crate::parts::validate_content_type(owner, selected.content_type)?;
        let xml = owner.blob();
        let shape_limits = self.semantic_limits().shape();
        let scene = crate::shape::Scene::read(xml, shape_limits)?;
        let targets = crate::opened::mixed::Targets::new(&scene, xml)?;
        let shape = targets.direct(scene.shape(key)?, "table_column")?;
        let crate::shape::Shape::Table(_) = shape else {
            return Err(invalid("the selected shape is not a table"));
        };
        let span = shape.common().span()?.range(xml.len())?;
        let grid = crate::table::columns::edit_grid(xml, span.clone(), change, false)?;
        let before_widths = &grid.widths;
        let before = before_widths.len();
        let cells = &grid.cells;
        if matches!(change, Change::Widths(_) | Change::Width { .. })
            && shape.transform()?.and_then(|t| t.extent()).is_none()
        {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                "resize_table_columns",
                "the table frame has no extent to synchronize",
            ));
        }
        if matches!(change, Change::Widths(_) | Change::Width { .. })
            && (before == 0 || cells.iter().any(|count| *count != before))
        {
            return Err(crate::Error::refused(
                litchi_core::edit::RefusalKind::UnsupportedTarget,
                "resize_table_columns",
                "the grid must have one column per table cell in each row",
            ));
        }
        let Some(splice) = grid.apply(xml, change)? else {
            return Ok((false, None));
        };
        let next = splice.xml;
        let staged = crate::shape::Scene::read(&next, shape_limits)?;
        let column_delta = |count: usize| match change {
            Change::Insert { .. } => count.checked_add(1),
            Change::Remove { .. } => count.checked_sub(1),
            Change::Move { .. }
            | Change::Width { .. }
            | Change::Widths(_)
            | Change::UniformRowHeight(_)
            | Change::Heights(_)
            | Change::InsertRow { .. }
            | Change::RemoveRow { .. }
            | Change::RowHeight { .. } => Some(count),
        };
        let mut expected_cells: Vec<Option<usize>> =
            cells.iter().copied().map(column_delta).collect();
        match change {
            Change::InsertRow { position, .. } => expected_cells.insert(position, Some(before)),
            Change::RemoveRow { row } => {
                expected_cells.remove(row);
            },
            Change::Move { .. }
            | Change::Width { .. }
            | Change::Widths(_)
            | Change::UniformRowHeight(_)
            | Change::Heights(_)
            | Change::Insert { .. }
            | Change::Remove { .. }
            | Change::RowHeight { .. } => {},
        }
        let targets = crate::opened::mixed::Targets::new(&staged, &next)?;
        let shape = targets.direct(staged.shape(key)?, "edit_table")?;

        let grid = crate::table::columns::edit_grid(
            &next,
            shape.common().span()?.range(next.len())?,
            change,
            true,
        )?;
        let inserted = splice
            .inserted
            .map(|offset| grid.inserted_position(change, offset))
            .transpose()?;
        if matches!(change, Change::Insert { .. } | Change::InsertRow { .. }) && inserted.is_none()
        {
            return Err(invalid("the table insertion produced no grid element"));
        }
        let widths = grid.widths;
        let staged_cells: Vec<_> = grid.cells.into_iter().map(Some).collect();
        let dimensions_match = match change {
            Change::Widths(_) | Change::Width { .. } => {
                let matches = match change {
                    Change::Width { column, width } => widths.iter().enumerate().all(|(i, w)| {
                        if i == column {
                            *w == width
                        } else {
                            before_widths.get(i) == Some(w)
                        }
                    }),
                    Change::Widths(all) => widths == all,
                    _ => false,
                };
                let total: i128 = widths.iter().copied().map(i128::from).sum();
                matches
                    && shape
                        .transform()?
                        .and_then(|t| t.extent())
                        .is_some_and(|size| i128::from(size.width().as_emu()) == total)
            },
            Change::UniformRowHeight(_) | Change::Heights(_) => {
                let total: i128 = grid.heights.iter().copied().map(i128::from).sum();
                let mut equal = shape
                    .transform()?
                    .and_then(|t| t.extent())
                    .is_some_and(|size| i128::from(size.height().as_emu()) == total);
                equal &= match change {
                    Change::Heights(all) => grid.heights == all,
                    Change::UniformRowHeight(expected) => {
                        grid.heights.iter().all(|height| *height == expected)
                    },
                    _ => unreachable!(),
                };
                equal
            },
            _ => true,
        };
        if staged.len() != scene.len()
            || Some(widths.len()) != column_delta(before)
            || staged_cells != expected_cells
            || !dimensions_match
        {
            return Err(invalid("the table column edit did not round-trip"));
        }
        self.working
            .get_part_mut(&selected.part_name)?
            .set_blob(next);
        self.note_scene_read(&selected.part_name);
        Ok((true, inserted))
    }
}

/// The table of the graphic frame at `span` of `xml`, with the owner's
/// namespace scope.
fn frame_table(xml: &[u8], span: std::ops::Range<usize>) -> Result<crate::table::Table<'_>> {
    let frame = xml
        .get(span.clone())
        .ok_or_else(|| invalid("the table frame span is outside its slide"))?;
    crate::table::Table::from_graphic_frame_with_context(frame, xml, span.start)
}

/// `tag` (a raw start tag) with the on/off attribute `name` written `"1"`
/// (`on`) or removed.
fn set_switch(tag: &[u8], name: &[u8], on: bool) -> Result<Vec<u8>> {
    let found = unqualified_attribute(tag, name);
    Ok(match (found, on) {
        (Some((value, _, _)), true) => {
            let mut out = tag[..value.start].to_vec();
            out.push(b'1');
            out.extend_from_slice(&tag[value.end..]);
            out
        },
        (Some((_, _, whole)), false) => {
            let mut start = whole.start;
            while start > 0 && tag[start - 1].is_ascii_whitespace() {
                start -= 1;
            }
            let mut out = tag[..start].to_vec();
            out.extend_from_slice(&tag[whole.end..]);
            out
        },
        (None, true) => {
            let close = if tag.ends_with(b"/>") {
                tag.len() - 2
            } else if tag.ends_with(b">") {
                tag.len() - 1
            } else {
                return Err(invalid("a table property tag is not closed"));
            };
            let mut close = close;
            while close > 0 && tag[close - 1].is_ascii_whitespace() {
                close -= 1;
            }
            let mut out = tag[..close].to_vec();
            out.push(b' ');
            out.extend_from_slice(name);
            out.extend_from_slice(b"=\"1\"");
            out.extend_from_slice(&tag[close..]);
            out
        },
        (None, false) => tag.to_vec(),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn switches_are_rewritten_lexically() {
        let tag = br#"<a:tblPr firstRow="1" bandRow="1">"#;
        assert_eq!(
            set_switch(tag, b"bandRow", false).unwrap(),
            br#"<a:tblPr firstRow="1">"#
        );
        assert_eq!(
            set_switch(tag, b"lastCol", true).unwrap(),
            br#"<a:tblPr firstRow="1" bandRow="1" lastCol="1">"#
        );
        assert_eq!(
            set_switch(br#"<a:tblPr firstRow="0"/>"#, b"firstRow", true).unwrap(),
            br#"<a:tblPr firstRow="1"/>"#
        );
    }

    #[test]
    fn table_switches_publish_and_no_ops_keep_the_slide() {
        let source = crate::Package::new().unwrap();
        let mut edit = source.edit().unwrap();
        let slide = edit.insert_slide(Position::new(0), "Blank").unwrap();
        let cells = vec![vec!["a".to_owned(), "b".to_owned()]];
        edit.add_table(slide.name(), &cells, (0, 0, 1_828_800, 914_400))
            .unwrap();
        assert!(!edit.set_table_properties(0_usize, 0_usize, |_| {}).unwrap());
        assert!(
            edit.set_table_properties(0_usize, 0_usize, |properties| {
                properties.last_row = true;
                properties.first_col = true;
                properties.band_row = false;
            })
            .unwrap()
        );
        assert!(
            edit.set_table_properties(0_usize, 0_usize, |properties| {
                properties.style_id = Some("{x}".to_owned());
            })
            .is_err()
        );
        let package = edit.commit().unwrap().into_package();
        let mut edit = package.edit().unwrap();
        assert!(
            !edit
                .set_table_properties(0_usize, 0_usize, |properties| properties.last_row = true)
                .unwrap()
        );
    }
}

#[cfg(test)]
#[test]
fn table_switch_edits_skip_prefixed_attribute_namesakes() {
    let before = br#"<a:tblPr xmlns:v="urn:vendor" v:bandRow="keep" bandRow="1"/>"#;
    assert_eq!(
        set_switch(before, b"bandRow", false).unwrap(),
        br#"<a:tblPr xmlns:v="urn:vendor" v:bandRow="keep"/>"#
    );
}

#[cfg(test)]
#[test]
fn frame_names_and_style_guids_preserve_foreign_and_equivalent_source() -> Result<()> {
    let source = crate::Package::new()?;
    let mut edit = source.edit()?;
    let slide = edit.insert_slide(Position::new(0), "Blank")?;
    edit.add_table(slide.name(), &[vec!["one".to_owned()]], (0, 0, 2, 2))?;
    let part = slide.part_name();
    let source = String::from_utf8(edit.working.get_part(part)?.blob().to_vec()).unwrap();
    let foreign = r#"<v:cNvPr xmlns:v="urn:vendor" id="77" name="vendor"/>"#;
    let xml = source.replacen(
        "<p:nvGraphicFramePr>",
        &format!("<p:nvGraphicFramePr>{foreign}"),
        1,
    );
    edit.working.get_part_mut(part)?.set_blob(xml.into_bytes());
    let before = edit.working.get_part(part)?.blob_arc();
    assert!(matches!(
        edit.set_shape_name(0usize, 0usize, "Updated grid"),
        Err(crate::Error::Refused(_))
    ));
    assert!(matches!(
        edit.set_shape_description(0usize, 0usize, Some("Description")),
        Err(crate::Error::Refused(_))
    ));
    assert_eq!(edit.working.get_part(part)?.blob(), before.as_slice());
    let foreign = r#"<v:other xmlns:v="urn:vendor" id="77" name="vendor"/>"#;
    let xml = source.replacen(
        "<p:nvGraphicFramePr>",
        &format!("<p:nvGraphicFramePr>{foreign}"),
        1,
    );
    edit.working.get_part_mut(part)?.set_blob(xml.into_bytes());
    assert!(edit.set_shape_name(0usize, 0usize, "Updated grid")?);
    assert!(edit.set_shape_description(0usize, 0usize, Some("Description"))?);
    assert!(
        std::str::from_utf8(edit.working.get_part(part)?.blob())
            .unwrap()
            .contains(foreign)
    );
    let id = "{5c22544a-7ee6-4342-b048-85bdc9fd1c3a}";
    assert!(edit.set_table_properties(0usize, 0usize, |p| p.style_id = Some(id.to_owned()))?);
    assert!(!edit.set_table_properties(0usize, 0usize, |p| p.style_id =
        Some(id.to_ascii_uppercase()))?);
    Ok(())
}

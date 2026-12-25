//! Worksheet charts: place, read, replace, move and remove.
//!
//! A chart of a binary workbook is the same frame and chart part as in an
//! XML workbook, so both use the shared frame functions. Charts are numbered
//! per worksheet in drawing order, ordinary and extended ones together, as
//! [`crate::Workbook::drawing_charts`] lists them.

use std::sync::Arc;

use litchi_drawingml::chart::edit::{AxisChange, SeriesFormat, format_worksheet_series};
use litchi_opc::PackURI;
use litchi_spreadsheet_drawing::Error as DrawingError;
use litchi_spreadsheet_drawing::chart::{format, frames};
use objects::ChartFrame;

use super::{
    Edit, Limits, LinkPolicy, PackageError, Result, drawing_layout, ensure_unshared, invalid,
    objects, unsupported_drawing,
};
use crate::builder::chart::Anchor;

/// The most charts one worksheet drawing may carry.
pub const MAX_CHARTS: usize = 4_096;

// The package editors report package and chart errors under their own type.
#[allow(
    clippy::wildcard_enum_match_arm,
    reason = "only the wrapped package and chart errors are told apart"
)]
fn shared(error: DrawingError) -> PackageError {
    match error {
        DrawingError::Opc(error) => error.into(),
        DrawingError::Drawing(error) => error.into(),
        error => error.into(),
    }
}

/// The drawing the last chart was added to, so that the next one does not
/// read it again. It holds for as long as the drawing keeps this markup.
#[derive(Debug, Clone)]
pub(super) struct Appended {
    drawing: PackURI,
    markup: Arc<Vec<u8>>,
    inventory: frames::Inventory,
    charts: usize,
}

impl Edit {
    /// What is known of `drawing` from adding the chart before.
    fn appended(&mut self, drawing: &PackURI) -> Result<Option<(frames::Inventory, usize)>> {
        let Some(last) = self.appended.take() else {
            return Ok(None);
        };
        let markup = self.staged.opc().get_part(drawing)?.blob_arc();
        Ok(
            (last.drawing == *drawing && Arc::ptr_eq(&last.markup, &markup))
                .then_some((last.inventory, last.charts)),
        )
    }

    fn chart_limits(&self) -> Limits {
        Limits::from_source_limits(self.staged.opc().read_limits())
    }

    fn chart_frames(&self, drawing: &PackURI) -> Result<Vec<ChartFrame>> {
        let part = self.staged.opc().get_part(drawing)?;
        Ok(objects::every_chart_frame(
            part.blob(),
            part.rels(),
            &self.chart_limits(),
        )?)
    }

    fn chart_frame(&self, sheet: usize, index: usize) -> Result<(PackURI, ChartFrame)> {
        let drawing = self.existing_drawing(sheet)?;
        let mut frames = self.chart_frames(&drawing)?;
        if index >= frames.len() {
            return Err(invalid("chart index outside the worksheet drawing"));
        }
        Ok((drawing, frames.swap_remove(index)))
    }

    /// The part of the chart at `index`, once the worksheet is known to show
    /// that chart and no other owner uses the part.
    fn selected_chart(&self, sheet: usize, index: usize, policy: LinkPolicy) -> Result<PackURI> {
        let drawing = self.checked_drawing(sheet, policy)?;
        let mut frames = self.chart_frames(&drawing)?;
        if index >= frames.len() {
            return Err(invalid("chart index outside the worksheet drawing"));
        }
        let ordinal = frames[..index].iter().filter(|f| !f.extended).count();
        let frame = frames.swap_remove(index);
        let target = if frame.extended {
            frame.target
        } else {
            self.checked_charts(sheet, policy)?
                .into_iter()
                .nth(ordinal)
                .filter(|target| target.is_equivalent_to(&frame.target))
                .ok_or_else(unsupported_drawing)?
        };
        ensure_unshared(self.staged.opc(), &target, policy)?;
        Ok(target)
    }

    /// The number of charts on the staged worksheet at `sheet`.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing sheet, a chartsheet or a malformed
    /// drawing.
    pub fn chart_count(&self, sheet: usize) -> Result<usize> {
        let worksheet = self.staged.worksheet(sheet)?;
        let rels = self.staged.opc().get_part(&worksheet)?.rels();
        match objects::drawing_of(rels)? {
            Some(drawing) => Ok(self.chart_frames(&drawing)?.len()),
            None => Ok(0),
        }
    }

    /// Place a chart part on a worksheet as a frame named `name`; returns
    /// the chart's index on the sheet. The worksheet gets a drawing part
    /// when it has none.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing sheet or a chartsheet, an invalid
    /// anchor or name, markup that is not a chart, a full drawing, or a
    /// signed workbook.
    pub fn add_chart(
        &mut self,
        sheet: usize,
        anchor: &Anchor,
        name: &str,
        xml: &[u8],
    ) -> Result<usize> {
        frames::validate_anchor(anchor).map_err(shared)?;
        let limits = self.chart_limits();
        let extended = frames::validate(xml, limits.max_drawing_bytes).map_err(shared)?;
        if name.contains('\0') {
            return Err(invalid("the chart name contains a NUL character"));
        }
        let drawing = self.drawing(sheet)?;
        let (mut inventory, before) = match self.appended(&drawing)? {
            Some((inventory, charts)) => (inventory, Some(charts)),
            None => (
                frames::inventory(self.staged.blob(&drawing)?).map_err(shared)?,
                None,
            ),
        };
        if inventory.frames.len() >= MAX_CHARTS {
            return Err(invalid("the worksheet drawing holds too many charts"));
        }
        let frame = frames::NewFrame {
            anchor,
            name,
            xml,
            extended,
        };
        let mut added = Vec::new();
        let id = frames::insert(
            self.staged.opc_mut()?,
            &drawing,
            &frame,
            &mut inventory,
            &mut added,
        );
        self.staged.touch(&drawing);
        for part in &added {
            self.staged.touch(part);
        }
        let id = id.map_err(shared)?;
        // The new frame is the last one of its drawing.
        let index = match before {
            Some(charts) => charts,
            None => self
                .chart_frames(&drawing)?
                .iter()
                .position(|frame| frame.relationship_id == id)
                .ok_or_else(|| invalid("the added chart did not read back"))?,
        };
        let markup = self.staged.opc().get_part(&drawing)?.blob_arc();
        self.appended = Some(Appended {
            drawing,
            markup,
            inventory,
            charts: index + 1,
        });
        Ok(index)
    }

    /// The markup of the chart at `index` on a staged worksheet.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing sheet or chart.
    pub fn chart(&self, sheet: usize, index: usize) -> Result<&[u8]> {
        let (_, frame) = self.chart_frame(sheet, index)?;
        self.staged.blob(&frame.target)
    }

    /// The two-cell anchor of the chart at `index` on a staged worksheet;
    /// `None` for another kind of anchor.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing sheet or chart, or a malformed anchor.
    pub fn chart_anchor(&self, sheet: usize, index: usize) -> Result<Option<Anchor>> {
        let (drawing, frame) = self.chart_frame(sheet, index)?;
        let frame = frames::Frame {
            anchor: frame.span,
            relationship_id: frame.relationship_id,
        };
        frames::anchor_of(self.staged.blob(&drawing)?, &frame).map_err(shared)
    }

    fn ordinary_chart(&self, sheet: usize, index: usize) -> Result<&[u8]> {
        let xml = self.chart(sheet, index)?;
        if litchi_drawingml::chart::chartex::is_chartex(xml) {
            return Err(unsupported_drawing());
        }
        Ok(xml)
    }

    /// Replace the markup of the chart at `index` on a worksheet. Returns
    /// whether anything changed. With `formatting`, the worksheet must also
    /// link the chart in a form that spreadsheet programs render.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing sheet or chart, a chart that another
    /// part uses too, markup that is not a chart of the same family, or a
    /// changed edit of a signed workbook.
    pub fn replace_chart(
        &mut self,
        sheet: usize,
        index: usize,
        xml: Vec<u8>,
        formatting: bool,
    ) -> Result<bool> {
        let policy = if formatting {
            LinkPolicy::Renderable
        } else {
            LinkPolicy::Exclusive
        };
        let target = self.selected_chart(sheet, index, policy)?;
        let current = self.staged.blob(&target)?;
        if current == xml.as_slice() {
            return Ok(false);
        }
        let limits = self.chart_limits();
        if formatting {
            drawing_layout(current, &limits, false)?
                .check_edit()
                .map_err(|_error| unsupported_drawing())?;
        }
        if xml.len() > limits.max_drawing_bytes {
            return Err(unsupported_drawing());
        }
        let extended = litchi_drawingml::chart::chartex::is_chartex(current);
        if frames::validate(&xml, limits.max_drawing_bytes).map_err(shared)? != extended {
            return Err(invalid(
                "a chart part keeps its family: ordinary and extended charts do not replace each other",
            ));
        }
        self.staged.replace_blob(&target, xml)
    }

    /// Format the series with this `c:idx` of the chart at `index`. Returns
    /// whether anything changed.
    ///
    /// # Errors
    ///
    /// As [`Edit::replace_chart`], and for an invalid series change.
    pub fn format_chart_series(
        &mut self,
        sheet: usize,
        index: usize,
        series: u32,
        changes: &[SeriesFormat],
    ) -> Result<bool> {
        match format_worksheet_series(self.ordinary_chart(sheet, index)?, series, changes)? {
            Some(xml) => self.replace_chart(sheet, index, xml, true),
            None => Ok(false),
        }
    }

    /// Format axes of the chart at `index` by their stable IDs. Returns
    /// whether anything changed.
    ///
    /// # Errors
    ///
    /// As [`Edit::replace_chart`], and for an invalid axis change.
    pub fn format_chart_axes(
        &mut self,
        sheet: usize,
        index: usize,
        changes: &[(u32, AxisChange)],
    ) -> Result<bool> {
        match format::axes(self.ordinary_chart(sheet, index)?, changes)? {
            Some(xml) => self.replace_chart(sheet, index, xml, true),
            None => Ok(false),
        }
    }

    /// Move or resize the chart at `index` on a worksheet. Returns whether
    /// anything changed; the frame, its name and its chart part are kept.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing sheet or chart, an invalid anchor, a
    /// chart placed by a one-cell or absolute anchor, or a changed edit of
    /// a signed workbook.
    pub fn move_chart(&mut self, sheet: usize, index: usize, anchor: &Anchor) -> Result<bool> {
        let (drawing, frame) = self.chart_frame(sheet, index)?;
        let frame = frames::Frame {
            anchor: frame.span,
            relationship_id: frame.relationship_id,
        };
        match frames::move_frame(self.staged.blob(&drawing)?, &frame, anchor).map_err(shared)? {
            Some(xml) => self.staged.replace_blob(&drawing, xml),
            None => Ok(false),
        }
    }

    /// Remove the chart at `index` on a worksheet: its frame, its
    /// relationship and its chart part, with the parts only it refers to.
    ///
    /// # Errors
    ///
    /// Returns an error for a missing sheet or chart, or a signed workbook.
    pub fn remove_chart(&mut self, sheet: usize, index: usize) -> Result<()> {
        let (drawing, frame) = self.chart_frame(sheet, index)?;
        let chart = frame.target;
        let frame = frames::Frame {
            anchor: frame.span,
            relationship_id: frame.relationship_id,
        };
        let mut removed = Vec::new();
        let result = frames::detach(
            self.staged.opc_mut()?,
            &drawing,
            &frame,
            chart,
            &mut removed,
        );
        self.staged.touch(&drawing);
        for part in &removed {
            self.staged.touch(part);
        }
        result.map_err(shared)
    }
}

#[cfg(test)]
mod tests {
    use litchi_drawingml::chart::authoring::{Kind, Series, Spec, Variant};

    use super::super::{ElementKind, Marker, Placement, ShapeSpec};
    use super::Anchor;
    use crate::Package;

    fn chart(kind: Kind, title: &str) -> Vec<u8> {
        Spec::new(Variant::new(kind))
            .with_title(title)
            .with_categories(["A", "B"])
            .with_series(Series::new("S", vec![1.0, 2.0]))
            .to_xml(None)
            .unwrap()
    }

    fn parts(package: &Package) -> Vec<String> {
        let mut names: Vec<_> = package
            .opc_package()
            .iter_parts()
            .map(|part| part.partname().as_str().to_owned())
            .filter(|name| name.contains("/charts/") || name.contains("/drawings/"))
            .collect();
        names.sort();
        names
    }

    #[test]
    fn charts_share_the_drawing_and_leave_no_parts_behind() {
        let package = Package::new().unwrap();
        let mut edit = package.edit_drawings().unwrap();
        assert_eq!(edit.chart_count(0).unwrap(), 0);
        let anchor = Anchor::new(1, 1, 8, 15);
        let line = chart(Kind::Line, "One");
        assert_eq!(edit.add_chart(0, &anchor, "Chart 1", &line).unwrap(), 0);
        let place = Placement::TwoCell {
            from: Marker::cell(0, 4),
            to: Marker::cell(2, 7),
        };
        edit.add_shape(0, &ShapeSpec::new(place, "Shape")).unwrap();
        let funnel = chart(Kind::Funnel, "Two");
        assert_eq!(edit.add_chart(0, &anchor, "Chart 2", &funnel).unwrap(), 1);
        let after = edit.commit().unwrap().into_package();
        let after = Package::from_bytes(&after.to_bytes().unwrap()).unwrap();
        let charts = after.workbook().unwrap().drawing_charts(0).unwrap();
        assert_eq!(charts.len(), 2);
        assert_eq!((&charts[0].xml, &charts[1].xml), (&line, &funnel));
        assert_eq!(charts[1].name.as_deref(), Some("Chart 2"));
        assert_eq!(
            parts(&after),
            [
                "/xl/charts/chart1.xml",
                "/xl/charts/chartEx1.xml",
                "/xl/charts/colors1.xml",
                "/xl/charts/style1.xml",
                "/xl/drawings/drawing1.xml",
            ]
        );

        let mut edit = after.edit_drawings().unwrap();
        let next = chart(Kind::Line, "Three");
        assert!(edit.replace_chart(0, 0, next.clone(), true).unwrap());
        assert!(!edit.replace_chart(0, 0, next, true).unwrap());
        assert!(edit.replace_chart(0, 1, line, false).is_err());
        assert!(edit.move_chart(0, 1, &Anchor::new(2, 2, 5, 5)).unwrap());
        edit.remove_chart(0, 1).unwrap();
        assert!(edit.remove_chart(0, 1).is_err());
        let last = edit.commit().unwrap().into_package();
        assert_eq!(
            parts(&last),
            ["/xl/charts/chart1.xml", "/xl/drawings/drawing1.xml"]
        );
        let shapes = last.workbook().unwrap().drawing_elements(0).unwrap();
        assert!(shapes.iter().any(|e| e.kind == ElementKind::Shape));
    }
}

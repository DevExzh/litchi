//! Workbook number formats used by charts.
use super::{Edit, Result, Styles, globals, invalid};
use crate::chart::{AxisChange, Location, PlotChange};

impl Edit {
    /// Give the labels of a chart axis their own number format, reusing or
    /// appending an entry of the workbook's format table. `axis` is an index
    /// in [`crate::builder::Chart::axes`].
    ///
    /// # Errors
    ///
    /// Refuses invalid codes, ambiguous charts or axes, protected charts and
    /// inconsistent or full format tables.
    #[inline(never)]
    pub fn set_chart_axis_number_format(
        &mut self,
        location: &Location,
        axis: usize,
        code: &str,
    ) -> Result<()> {
        if !crate::NumberFormat::is_valid_code(code) {
            return Err(invalid("invalid BIFF8 number format code"));
        }
        self.ensure_ready()?;
        let global = globals(&self.stream)?;
        let mut styles = Styles::read(&self.stream, &global)?;
        let id = styles.number_format(code)?;
        self.set_chart_plot(
            location,
            PlotChange::Axis(axis, AxisChange::NumberFormat(id)),
        )?;
        // The chart follows the globals, whose offsets are still valid.
        styles.publish(&mut self.stream, &global)
    }
}

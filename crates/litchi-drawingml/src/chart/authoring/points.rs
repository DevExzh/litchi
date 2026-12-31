//! Series fills needed before serializing point overrides.
use super::Spec;
use crate::chart::edit::formatting::Formatting;

impl Spec {
    /// Add a constant line independently of the workbook's data columns.
    #[must_use]
    pub fn with_reference_line(mut self, line: crate::chart::edit::ReferenceLine) -> Self {
        self.reference = Some(Box::new(line));
        self
    }

    /// Move the host's series fills ahead of point overrides that inherit them.
    #[doc(hidden)]
    pub fn prepare_point_fills(&mut self, style: &mut Formatting) {
        if (style.all_series.is_some() || !style.series.is_empty())
            && (self.reference.is_some() || self.formats.iter().any(|f| f.is_point()))
        {
            self.point_fills = Some(Box::new(Formatting {
                all_series: style.all_series.take(),
                series: std::mem::take(&mut style.series),
                ..Formatting::default()
            }));
        }
    }
}

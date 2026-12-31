//! Additional worksheet chart properties. Existing summaries keep their
//! original parser, including its handling of unsupported chart families.

use crate::error::{Code, Error, Result};
use crate::format::chart::{LazySummary, Summary};
use crate::node::Value;
use litchi_sheet::drawing::plot::Properties;
#[cfg(feature = "xlsx")]
use sha2::{Digest, Sha256};
use std::{borrow::Cow, sync::Arc};

#[derive(Debug)]
pub(crate) struct Part {
    summary: LazySummary,
    /// The part's SHA-256, by which the XLSX editor finds the chart.
    #[cfg(feature = "xlsx")]
    pub(crate) digest: [u8; 32],
    properties: std::sync::OnceLock<Option<Properties>>,
    read_plot: fn(&[u8]) -> Option<Properties>,
}

fn text(value: &Option<String>) -> Option<Value<'_>> {
    value.as_deref().map(|s| Value::Text(Cow::Borrowed(s)))
}
impl Part {
    pub(crate) fn new(xml: Vec<u8>, read_plot: fn(&[u8]) -> Option<Properties>) -> Self {
        Self {
            read_plot,
            properties: std::sync::OnceLock::new(),
            #[cfg(feature = "xlsx")]
            digest: Sha256::digest(&xml).into(),
            summary: LazySummary::new(xml),
        }
    }
    pub(crate) fn get(&self) -> Result<&Arc<Summary>> {
        self.summary.get()
    }

    // ChartEx axes use the selected chart part. The drawing editor
    // resolves series and axes only for classic charts.
    pub(crate) fn classic_formatting(
        &self,
        edit: &crate::format::chart::ChartEdit,
    ) -> Result<bool> {
        Ok(!edit.formats.is_empty()
            || !edit.sources.is_empty()
            || (!edit.axis_changes.is_empty() && !self.get()?.extended))
    }

    // Edits use the shared chart reader. Project worksheet-specific
    // plot data only when a property read needs it.
    fn properties(&self) -> Option<&Properties> {
        self.properties
            .get_or_init(|| (self.read_plot)(&self.summary.xml))
            .as_ref()
    }

    pub(crate) fn axis(&self, id: u32, index: usize) -> Option<Value<'_>> {
        let a = self.properties()?.axes.get(&id)?;
        match index {
            4 => a.visible.map(Value::Bool),
            5 => a.major_gridlines.map(Value::Bool),
            6 => a.minor_gridlines.map(Value::Bool),
            7 => a.major_unit.and_then(Value::number),
            8 => a.minor_unit.and_then(Value::number),
            9 => text(&a.format),
            _ => None,
        }
    }
    pub(crate) fn series(&self, id: u32, index: usize) -> Option<Value<'_>> {
        if !(4..=9).contains(&index) {
            return None;
        }
        let s = self.properties()?.series.get(&id)?;
        match index {
            4 => text(&s.marker),
            5 => s.marker_size.map(|v| Value::Int(v.into())),
            6 => s
                .marker_color
                .map(|[r, g, b]| Value::Text(Cow::Owned(format!("#{r:02X}{g:02X}{b:02X}")))),
            7 => s.smooth.map(Value::Bool),
            8 => s
                .line_width
                .and_then(|w| Value::number(f64::from(w) / 12_700.0)),
            9 => text(&s.line_dash),
            _ => None,
        }
    }

    /// Calc represents minor intervals as a whole number of subdivisions.
    /// Check both intervals, including the one left unchanged by the caller.
    pub(crate) fn check_intervals(
        &self,
        changes: &crate::format::chart::axis::Changes,
    ) -> Result<()> {
        use litchi_drawingml::chart::edit::AxisChange;
        let Some(&(id, _)) = changes
            .iter()
            .find(|(_, c)| matches!(c, AxisChange::MajorUnit(_) | AxisChange::MinorUnit(_)))
        else {
            return Ok(());
        };
        let unavailable = || {
            Error::new(
                Code::UnsupportedCapability,
                "the worksheet chart cannot represent these axis intervals",
            )
        };
        let (mut major, mut minor) = self.get()?.axis_intervals(id).ok_or_else(unavailable)?;
        for (_, change) in changes {
            match change {
                AxisChange::MajorUnit(n) => major = Some(*n),
                AxisChange::MinorUnit(n) => minor = Some(*n),
                _ => {},
            }
        }
        if [major, minor]
            .into_iter()
            .flatten()
            .any(|v| !(1e-12..=1e12).contains(&v))
        {
            return Err(Error::new(
                Code::InvalidValue,
                "invalid chart axis interval",
            ));
        }
        if let Some(minor) = minor {
            let divisions = major.ok_or_else(unavailable)? / minor;
            let whole = divisions.round();
            if !(2.0..=10.0).contains(&whole) || (whole - divisions).abs() > f64::EPSILON * whole {
                return Err(unavailable());
            }
        }
        Ok(())
    }
}

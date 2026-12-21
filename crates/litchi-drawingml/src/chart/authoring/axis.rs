//! Retain the supported classic axis properties when a chart is rebuilt.
use super::{Axis, CATEGORY_AXIS_ID, Spec, VALUE_AXIS_ID};
use crate::chart::axis::{AxisCrossBetween, AxisCrossMode};
use crate::chart::edit::AxisChange as Change;
use crate::chart::types::{AxisOrientation, TickLabelPosition, TickMark};
use crate::chart::{ShapeProperties, TextProperties};

#[derive(Debug, Clone, PartialEq, Default)]
pub(super) struct AxisFormatting {
    pub(super) changes: Vec<(u32, Change)>,
    fragments: Vec<(u32, Option<ShapeProperties>, Option<TextProperties>)>,
}

impl Spec {
    /// Apply a change to the horizontal or vertical axis of a classic chart.
    #[must_use]
    pub fn with_axis_change(mut self, category: bool, change: Change) -> Self {
        let id = if category {
            CATEGORY_AXIS_ID
        } else {
            VALUE_AXIS_ID
        };
        self.axis_format.changes.push((id, change));
        self
    }
}

impl AxisFormatting {
    pub(super) fn restore(&self, axis: &mut Axis) {
        if let Some((_, sp, tx)) = self
            .fragments
            .iter()
            .find(|(id, _, _)| *id == axis.axis_id())
        {
            axis.common_mut().shape_properties.clone_from(sp);
            axis.common_mut().text_properties.clone_from(tx);
        }
    }

    pub(super) fn capture(&mut self, axis: &Axis) {
        let id = axis.axis_id();
        if !matches!(id, CATEGORY_AXIS_ID | VALUE_AXIS_ID) {
            return;
        }
        let c = axis.common();
        let mut add = |v| self.changes.push((id, v));
        if c.deleted {
            add(Change::Visible(false))
        }
        if c.orientation != AxisOrientation::MinMax {
            add(Change::Orientation(c.orientation))
        }
        if c.major_tick_mark != TickMark::Out {
            add(Change::MajorTick(c.major_tick_mark))
        }
        if c.minor_tick_mark != TickMark::None {
            add(Change::MinorTick(c.minor_tick_mark))
        }
        if c.tick_label_position != TickLabelPosition::NextTo {
            add(Change::TickLabels(c.tick_label_position))
        }
        if let Some(v) = c.crosses_at {
            add(Change::CrossesAt(v))
        } else if c.cross_mode != AxisCrossMode::AutoZero {
            add(Change::Crosses(c.cross_mode))
        }
        if let Some(v) = &c.number_format
            && !v.source_linked
        {
            add(Change::Format(v.format_code.clone()))
        }
        if c.shape_properties.is_some() || c.text_properties.is_some() {
            self.fragments
                .push((id, c.shape_properties.clone(), c.text_properties.clone()));
        }
        if id == CATEGORY_AXIS_ID {
            if c.show_major_gridlines {
                add(Change::MajorGridlines(true))
            }
            if c.show_minor_gridlines {
                add(Change::MinorGridlines(true))
            }
        }
        match axis {
            Axis::Category(a) => {
                if let Some(v) = a.label_offset
                    && v != 100
                {
                    add(Change::LabelOffset(v))
                }
                if let Some(v) = a.tick_label_skip {
                    add(Change::TickLabelSkip(v))
                }
            },
            Axis::Value(a) => {
                if a.log_base.is_some() {
                    add(Change::LogBase(a.log_base))
                }
                if let Some(v) = a.minor_unit {
                    add(Change::MinorUnit(v))
                }
                if let Some(v) = a.display_units.as_ref().and_then(|u| u.built_in_unit) {
                    add(Change::DisplayUnits(Some(v)))
                }
                if a.cross_between != AxisCrossBetween::Between {
                    add(Change::CrossBetween(a.cross_between))
                }
            },
            _ => {},
        }
    }
}

//! Manual placement of the inner plot, title and legend in a classic chart.

use super::{Chart, Spec};
use crate::chart::Layout;

/// Manual layout records for a classic chart.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Layouts {
    /// Plot rectangle.
    pub plot: Option<Layout>,
    /// Title position.
    pub title: Option<Layout>,
    /// Legend rectangle.
    pub legend: Option<Layout>,
}

impl Spec {
    /// Set the manual placements for this classic chart.
    pub fn set_layouts(&mut self, layouts: Layouts) {
        self.layouts = Some(Box::new(layouts));
    }

    pub(super) fn read_layouts(&mut self, chart: &Chart) {
        let plot = chart
            .plot_area
            .layout
            .as_ref()
            .filter(|layout| **layout != Layout::default());
        let title = chart.title_layout.as_ref();
        let legend = chart.legend.as_ref().and_then(|l| l.layout.as_ref());
        if plot.is_some() || title.is_some() || legend.is_some() {
            self.set_layouts(Layouts {
                plot: plot.cloned(),
                title: title.cloned(),
                legend: legend.cloned(),
            });
        }
    }

    pub(super) fn apply_layouts(&self, chart: &mut Chart) {
        if let Some(layouts) = &self.layouts {
            chart.plot_area.layout.clone_from(&layouts.plot);
            chart.title_layout.clone_from(&layouts.title);
            if let Some(legend) = &mut chart.legend {
                legend.layout.clone_from(&layouts.legend);
            }
        }
    }
}

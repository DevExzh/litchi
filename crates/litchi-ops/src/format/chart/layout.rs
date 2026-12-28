//! Manual chart coordinates are fractions of the chart frame.
use super::{
    Assigned, Chart, Result, admission::unsupported, formatting::Field, invalid, text_value,
};
use crate::node::Value;
use litchi_drawingml::chart::{
    Layout,
    authoring::Layouts,
    types::{LayoutMode, LayoutTarget},
};

#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "docx"))]
impl<S, const N: usize, const A: usize> super::ChartTable<S, N, A> {
    pub(crate) fn format_key(&self, index: usize) -> Option<super::FormatKey> {
        Some(
            super::FORMAT_PROPS
                .get(index.checked_sub(self.format_start)?)?
                .0,
        )
    }
}

#[cfg(feature = "xlsx")]
pub(crate) fn is_layout_key(key: &str) -> bool {
    super::format_index(key).is_some_and(|i| super::FORMAT_PROPS[i].0.is_layout())
}

#[cfg(any(feature = "xlsx", feature = "xlsb", feature = "docx"))]
impl super::FormatKey {
    pub(crate) fn is_layout(self) -> bool {
        matches!(self, Self::Formatting(f) if f.is_layout())
    }
}

impl Field {
    pub(super) fn is_layout(self) -> bool {
        (Self::PlotX as u8..=Self::PlotLayout as u8).contains(&(self as u8))
    }
}

// Plot and legend register x, y, w, h in that order. Title has only x and y.
fn slot(field: Field) -> usize {
    (field as usize - Field::PlotX as usize) % 4
}

fn fraction(n: f64, i: usize) -> bool {
    (0.0..=1.).contains(&n) && (i < 2 || n > 0.)
}

pub(super) fn assign(layouts: &mut Layouts, field: Field, number: f64, text: &str) -> Result<()> {
    use Field::*;
    let bad = || {
        invalid(
            "expected chart fractions from 0 to 1 with positive sizes",
            field.name(),
        )
    };
    let duplicate = || Assigned::duplicate(field.name(), field.name());
    let target = match field {
        TitleX | TitleY => &mut layouts.title,
        LegendX | LegendY | LegendW | LegendH => &mut layouts.legend,
        _ => &mut layouts.plot,
    };
    let layout = target.get_or_insert_default();
    let mut parts = text.split(',');
    let fields = [
        &mut layout.x,
        &mut layout.y,
        &mut layout.width,
        &mut layout.height,
    ];
    for (i, v) in fields.into_iter().enumerate() {
        let n = if field == PlotLayout {
            parts
                .next()
                .and_then(|p| p.trim().parse().ok())
                .ok_or_else(bad)?
        } else if i == slot(field) {
            number
        } else {
            continue;
        };
        if !fraction(n, i) {
            return Err(bad());
        }
        if v.replace(n).is_some() {
            return Err(duplicate());
        }
    }
    if field == PlotLayout && parts.next().is_some() {
        return Err(bad());
    }
    if layout.x.is_some() {
        layout.x_mode = Some(LayoutMode::Edge)
    }
    if layout.y.is_some() {
        layout.y_mode = Some(LayoutMode::Edge)
    }
    Ok(())
}

pub(super) fn value(chart: &Chart, field: Field) -> Option<Value<'static>> {
    use Field::*;
    let layout = match field {
        TitleX | TitleY => chart.title_layout.as_ref()?,
        LegendX | LegendY | LegendW | LegendH => chart.legend.as_ref()?.layout.as_ref()?,
        _ => {
            let p = chart.plot_area.layout.as_ref()?;
            if (field == PlotX && p.width.is_none_or(|w| w <= 0.))
                || (field == PlotY && p.height.is_none_or(|h| h <= 0.))
            {
                return None;
            }
            p
        },
    };
    let values = [layout.x, layout.y, layout.width, layout.height];
    let modes = [
        layout.x_mode,
        layout.y_mode,
        layout.width_mode,
        layout.height_mode,
    ];
    // Factor positions are offsets from Excel's automatic placement.
    // Edge dimensions describe the opposite edge instead of a size.
    let get = |i: usize| {
        values[i].filter(|&n| fraction(n, i) && (modes[i] == Some(LayoutMode::Edge)) == (i < 2))
    };
    if field == PlotLayout {
        Some(text_value(format!(
            "{},{},{},{}",
            get(0)?,
            get(1)?,
            get(2)?,
            get(3)?
        )))
    } else {
        Value::number(get(slot(field))?)
    }
}

// Excel honors a manual plot origin only on an axis with an explicit span.
// Check the complete request before looking at the original dimensions.
pub(super) fn prepare(layouts: &mut Layouts, chart: Option<&Chart>) -> Result<()> {
    if let Some(plot) = &mut layouts.plot {
        let old = chart.and_then(|c| c.plot_area.layout.as_ref());
        if plot.x.is_some() && plot.width.or_else(|| old?.width).is_none_or(|w| w <= 0.) {
            return Err(unsupported(
                Field::PlotX.name(),
                "plotArea.x requires plotArea.w",
            ));
        }
        if plot.y.is_some() && plot.height.or_else(|| old?.height).is_none_or(|h| h <= 0.) {
            return Err(unsupported(
                Field::PlotY.name(),
                "plotArea.y requires plotArea.h",
            ));
        }
        if old.is_none_or(|l| *l == Layout::default()) {
            plot.target = Some(LayoutTarget::Inner);
        }
        size_modes(plot, old);
    }
    if let Some(legend) = &mut layouts.legend {
        size_modes(
            legend,
            chart.and_then(|c| c.legend.as_ref()?.layout.as_ref()),
        );
    }
    Ok(())
}

fn size_modes(next: &mut Layout, old: Option<&Layout>) {
    if let Some(old) = old {
        if next.width.is_some() && old.width_mode == Some(LayoutMode::Edge) {
            next.width_mode = Some(LayoutMode::Factor);
        }
        if next.height.is_some() && old.height_mode == Some(LayoutMode::Edge) {
            next.height_mode = Some(LayoutMode::Factor);
        }
    }
}

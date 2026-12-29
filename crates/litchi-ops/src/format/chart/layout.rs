//! Manual chart coordinates are fractions of the chart frame.
use super::{
    Assigned, Chart, Result, admission::unsupported, formatting::Field, invalid, text_value,
};
use crate::{node::Value, value::Scalar};
use litchi_drawingml::chart::{
    Layout,
    authoring::Layouts,
    edit::LayoutReset,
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

pub(crate) fn is_layout_key(key: &str) -> bool {
    super::format_index(key).is_some_and(|i| super::FORMAT_PROPS[i].0.is_layout())
}

impl super::FormatKey {
    pub(crate) fn is_layout(self) -> bool {
        matches!(self, Self::Formatting(f) if f.is_layout())
    }
}

impl Field {
    pub(super) fn is_layout(self) -> bool {
        (Self::PlotX as u8..=Self::PlotTarget as u8).contains(&(self as u8))
    }
}

// Plot and legend register x, y, w, h in that order. Title has only x and y.
fn slot(field: Field) -> usize {
    (field as usize - Field::PlotX as usize) % 4
}

fn fraction(n: f64, i: usize) -> bool {
    (0.0..=1.).contains(&n) && (i < 2 || n > 0.)
}

#[derive(Debug, Default)]
pub(super) struct Changes {
    pub(super) set: Layouts,
    pub(super) reset: LayoutReset,
}

impl super::ChartEdit {
    // A new position replaces a manual legend unless this same request
    // specifies coordinates. Repeating the current position is a no-op.
    pub(super) fn position_legend(&mut self, old: Option<super::LegendPosition>) {
        if let Some(Some(next)) = self.legend
            && old.is_some_and(|position| position != next)
        {
            let change = self.formatting.get_or_insert_default();
            let layouts = change.layouts.get_or_insert_default();
            if layouts.set.legend.is_none() && !layouts.reset.legend.contains(&true) {
                layouts.reset.legend = [true; 4];
                change.mark_legend_layout();
            }
        }
    }
}

pub(super) fn assign(
    layouts: &mut Changes,
    field: Field,
    value: Option<Scalar<'_>>,
    text: &str,
) -> Result<()> {
    use Field::*;
    let bad = || {
        invalid(
            "expected chart fractions from 0 to 1 with positive sizes",
            field.name(),
        )
    };
    let duplicate = || Assigned::duplicate(field.name(), field.name());
    let (target, reset) = match field {
        TitleX | TitleY | TitleLayout => (&mut layouts.set.title, &mut layouts.reset.title),
        LegendX | LegendY | LegendW | LegendH | LegendLayout => {
            (&mut layouts.set.legend, &mut layouts.reset.legend)
        },
        _ => (&mut layouts.set.plot, &mut layouts.reset.plot),
    };
    let mut layout = target.take().unwrap_or_default();
    let whole = matches!(field, PlotLayout | TitleLayout | LegendLayout);
    let auto = text.eq_ignore_ascii_case("none") || text.eq_ignore_ascii_case("auto");
    let mut parts = text.split(',');
    let fields = [
        &mut layout.x,
        &mut layout.y,
        &mut layout.width,
        &mut layout.height,
    ];
    for (i, v) in fields.into_iter().enumerate() {
        if (!whole && i != slot(field)) || (field == TitleLayout && i >= 2 && !auto) {
            continue;
        }
        if v.is_some() || reset[i] {
            return Err(duplicate());
        }
        if auto {
            reset[i] = true;
            continue;
        }
        let n = if whole {
            parts
                .next()
                .and_then(|p| p.trim().parse().ok())
                .ok_or_else(bad)?
        } else {
            match value {
                Some(Scalar::Number(n)) => n,
                Some(Scalar::Int(n)) => n as f64,
                Some(Scalar::Text(_)) => crate::value::parse_number(text).map_err(|_| bad())?,
                _ => return Err(bad()),
            }
        };
        if !fraction(n, i) {
            return Err(bad());
        }
        *v = Some(n);
    }
    if whole && !auto && parts.next().is_some() {
        return Err(bad());
    }
    if layout.x.is_some() {
        layout.x_mode = Some(LayoutMode::Edge)
    }
    if layout.y.is_some() {
        layout.y_mode = Some(LayoutMode::Edge)
    }
    *target = (layout != Layout::default()).then_some(layout);
    Ok(())
}

pub(super) fn value(chart: &Chart, field: Field) -> Option<Value<'static>> {
    use Field::*;
    let layout = match field {
        TitleX | TitleY | TitleLayout => chart.title_layout.as_ref()?,
        LegendX | LegendY | LegendW | LegendH | LegendLayout => {
            chart.legend.as_ref()?.layout.as_ref()?
        },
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
    if field == PlotTarget {
        values
            .iter()
            .any(Option::is_some)
            .then(|| text_value(layout.target.unwrap_or(LayoutTarget::Outer).xml_value()))
    } else if field == TitleLayout {
        Some(text_value(format!("{},{}", get(0)?, get(1)?)))
    } else if matches!(field, PlotLayout | LegendLayout) {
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
pub(super) fn prepare(change: &mut Changes, chart: Option<&Chart>) -> Result<()> {
    let layouts = &mut change.set;
    if let Some(plot) = &mut layouts.plot {
        let old = chart.and_then(|c| c.plot_area.layout.as_ref());
        if plot.x.is_some()
            && (change.reset.plot[2] || plot.width.or_else(|| old?.width).is_none_or(|w| w <= 0.))
        {
            return Err(unsupported(
                Field::PlotX.name(),
                "plotArea.x requires plotArea.w",
            ));
        }
        if plot.y.is_some()
            && (change.reset.plot[3] || plot.height.or_else(|| old?.height).is_none_or(|h| h <= 0.))
        {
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
    for (next, reset, old) in [
        (
            &mut layouts.plot,
            &mut change.reset.plot,
            chart.and_then(|c| c.plot_area.layout.as_ref()),
        ),
        (
            &mut layouts.title,
            &mut change.reset.title,
            chart.and_then(|c| c.title_layout.as_ref()),
        ),
        (
            &mut layouts.legend,
            &mut change.reset.legend,
            chart.and_then(|c| c.legend.as_ref()?.layout.as_ref()),
        ),
    ] {
        if next.as_ref().and_then(|l| l.x).is_some() {
            continue;
        }
        let y = next.as_ref().and_then(|l| l.y);
        // Office reads y as zero without an x value, even with both modes
        // present. A zero factor is an offset from the automatic position.
        if reset[1] {
            if old.is_some_and(|l| {
                l.y.is_some() && l.x == Some(0.) && l.x_mode == Some(LayoutMode::Factor)
            }) {
                reset[0] = true;
            }
        } else if (reset[0] && y.or_else(|| old?.y).is_some())
            || (y.is_some() && old.is_none_or(|l| l.x.is_none()))
        {
            reset[0] = false;
            let layout = next.get_or_insert_default();
            layout.x_mode = Some(LayoutMode::Factor);
            layout.x = Some(0.);
        }
    }
    Ok(())
}

// An older dump could restore a y-only position. Permit exactly the
// zero-offset spelling that keeps that y position in Office.
#[cfg(any(feature = "xlsx", feature = "xlsb"))]
pub(crate) fn replays(kind: super::Kind, source: &[u8], rebuilt: &[u8]) -> bool {
    const OLD: &str = r#"<c:yMode val="edge"/><c:y "#;
    const NEW: &str = r#"<c:xMode val="factor"/><c:yMode val="edge"/><c:x val="0"/><c:y "#;
    if kind.matches_rebuild(source, rebuilt) {
        return true;
    }
    if kind.is_extended()
        || source.len() >= rebuilt.len()
        || rebuilt.len() - source.len() > 3 * (NEW.len() - OLD.len())
    {
        return false;
    }
    let (Ok(mut old), Ok(mut new)) = (std::str::from_utf8(source), std::str::from_utf8(rebuilt))
    else {
        return false;
    };
    while let Some((prefix, tail)) = old.split_once(OLD) {
        let prefix = prefix
            .strip_suffix(r#"<c:xMode val="edge"/>"#)
            .unwrap_or(prefix);
        let Some(rest) = new.strip_prefix(prefix).and_then(|s| s.strip_prefix(NEW)) else {
            return false;
        };
        old = tail;
        new = rest;
    }
    old == new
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

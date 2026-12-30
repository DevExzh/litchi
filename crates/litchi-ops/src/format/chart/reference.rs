//! A target line is a separate plot. Keep it out of data edits and the
//! embedded workbook and resize it after the data series have changed.
use super::{
    Chart, ChartEdit, Edited, Kind, ReferenceLine, Result, Scalar, Summary, TypeGroup, Variant,
    admission::unsupported, argb, invalid, points, series, title_text,
};
use crate::format::chart_attr::get;
use litchi_drawingml::chart::Limits;
use litchi_drawingml::line::PresetDash;

pub(super) const KEY: &str = "referenceline";

pub(super) fn parse(
    value: Option<Scalar<'_>>,
    variant: Option<Variant>,
) -> Result<Option<Box<ReferenceLine>>> {
    let bad = || {
        invalid(
            "use value[:color[:label[:dash]]] or none for a reference line",
            KEY,
        )
    };
    let Some(Scalar::Text(text)) = value else {
        return Err(bad());
    };
    if text.trim().eq_ignore_ascii_case("none") {
        return Ok(None);
    }
    let mut parts = text.split(':').map(str::trim);
    let value = parts
        .next()
        .and_then(|s| s.parse::<f64>().ok())
        .filter(|n| n.is_finite())
        .ok_or_else(bad)?;
    let first = parts.next().unwrap_or_default();
    let second = parts.next().unwrap_or_default();
    let (color, label) = if !first.is_empty()
        && argb(first, KEY).is_err()
        && (second.is_empty() || argb(second, KEY).is_ok())
    {
        (second, first)
    } else {
        (first, second)
    };
    let color = argb(if color.is_empty() { "FF0000" } else { color }, KEY)?;
    let label = if label.is_empty() { "Target" } else { label }.to_owned();
    let dash = parts
        .next()
        .map(series::dash)
        .transpose()
        .map_err(|_| bad())?
        .unwrap_or(PresetDash::Dash);
    if parts.next().is_some() || label.chars().any(char::is_control) {
        return Err(bad());
    }
    if !variant.is_some_and(|v| {
        !v.three_d && matches!(v.kind, Kind::Column | Kind::Line | Kind::Area | Kind::Combo)
    }) {
        return Err(unsupported(
            KEY,
            "a reference line needs a two-dimensional column, line or area plot",
        ));
    }
    Ok(Some(Box::new(ReferenceLine {
        value,
        color,
        label,
        dash,
    })))
}

#[derive(Clone, Debug)]
pub(super) struct Target {
    index: u32,
    size: usize,
    line: ReferenceLine,
}

fn marked(series: &litchi_drawingml::chart::Series) -> Option<bool> {
    let xml = series.extension_list.as_ref()?.as_xml();
    memchr::memmem::find(xml, ReferenceLine::ID.as_bytes())?;
    let mut reader = quick_xml::reader::NsReader::from_reader(xml);
    use quick_xml::{events::Event, name::ResolveResult};
    loop {
        match reader.read_resolved_event().ok()? {
            (ResolveResult::Bound(ns), Event::Start(e) | Event::Empty(e))
                if e.local_name().as_ref() == b"uniqueId"
                    && ns.as_ref() == b"http://schemas.microsoft.com/office/drawing/2014/chart" =>
            {
                return Some(
                    e.try_get_attribute("val").ok()??.value.as_ref()
                        == ReferenceLine::ID.as_bytes(),
                );
            },
            (_, Event::Eof) => return None,
            _ => {},
        }
    }
}

pub(super) fn take(chart: &mut Chart) -> Option<Box<Target>> {
    let groups = &mut chart.plot_area.type_groups;
    let mut found = None;
    for (g, group) in groups.iter().enumerate() {
        if let TypeGroup::Line(group) = group {
            for (i, series) in group.common.series.iter().enumerate() {
                if marked(series) == Some(true) && found.replace((g, i)).is_some() {
                    return None;
                }
            }
        }
    }
    let (g, i) = found?;
    let line = &groups[g].common().series[i];
    let data = line.values.as_ref()?;
    let value = *data.values.first()?;
    if data.source_ref.is_some() || !data.values.iter().all(|&x| x == value) {
        return None;
    }
    let shape = line.shape_properties.as_ref()?.as_xml();
    let result = ReferenceLine {
        value,
        label: title_text(line.title.as_ref())?,
        color: points::color(shape, true)?,
        dash: series::dash(&get(shape, "ln prstDash", b"val")?).ok()?,
    };
    let target = Target {
        index: line.index,
        size: data.values.len(),
        line: result,
    };
    if groups[g].common().series.len() == 1 {
        if groups.len() == 1 {
            return None;
        }
        groups.remove(g);
    } else {
        groups[g].common_mut().series.remove(i);
    }
    Some(Box::new(target))
}

pub(super) fn display(target: &Target) -> crate::node::Value<'static> {
    let line = &target.line;
    super::text_value(format!(
        "{}:{}:{}:{}",
        line.value,
        line.color,
        line.label,
        line.dash.as_str()
    ))
}

impl ChartEdit {
    pub(crate) fn apply(mut self, xml: Vec<u8>, embedded: bool) -> Result<Option<Edited>> {
        let marked = memchr::memmem::find(&xml, ReferenceLine::ID.as_bytes()).is_some();
        if !marked && self.reference.is_none() {
            return self.apply_plain(xml, embedded);
        }
        let unavailable = || {
            unsupported(
                KEY,
                "the reference line needs two or more categories and a compatible plot",
            )
        };
        let old = if marked {
            Summary::read(&xml)?.reference
        } else {
            None
        };
        let desired = self
            .reference
            .take()
            .unwrap_or_else(|| old.as_ref().map(|t| Box::new(t.line.clone())));
        if desired.as_deref() == old.as_ref().map(|t| &t.line) && self.is_empty() {
            return Ok(None);
        }
        // Keep Office's series formatting and other extensions on an in-place
        // change. Literal target values never update the embedded worksheet.
        if let (Some(target), Some(next)) = (&old, &desired)
            && self.rebuild.is_none()
            && self.categories.is_none()
            && self.series_values.is_empty()
            && self.sources.is_empty()
            && self.formats.is_empty()
            && self.formatting.is_none()
        {
            let names = !self.series_names.is_empty();
            let id = target.index;
            if target.line.label != next.label {
                self.series_names.push((id, Some(next.label.clone())));
            }
            if target.line.value != next.value {
                self.series_values.push((id, vec![next.value; target.size]));
            }
            if target.line.color != next.color {
                self.series_colors.push((id, Some(next.color)));
            }
            if target.line.dash != next.dash {
                self.formats
                    .push((Some(id), KEY, super::SeriesFormat::Dash(next.dash)));
            }
            // The shared line writer uses compact leaves in every host.
            let mut result = self.apply_plain(xml, true)?;
            if let Some(edit) = &mut result {
                edit.data_changed = false;
                edit.names_changed = names;
            }
            return Ok(result);
        }
        let plain = if let Some(target) = old {
            let data = ReferenceLine::detach(&xml, target.index).map_err(|_| unavailable())?;
            if desired.is_some() {
                let chart =
                    litchi_drawingml::chart::reader::read(data.as_slice(), &Limits::DEFAULT)
                        .map_err(|e| super::parsed(e, "chart part"))?;
                if target.line.attach(&data, &chart).ok().as_deref() != Some(xml.as_slice()) {
                    return Err(unsupported(
                        KEY,
                        "the reference line contains additional formatting",
                    ));
                }
            }
            data
        } else {
            xml.clone()
        };
        let mut result = if self.is_empty() {
            None
        } else {
            self.apply_plain(plain.clone(), embedded)?
        }
        .unwrap_or(Edited {
            xml: plain,
            data_changed: false,
            names_changed: false,
            spec: None,
        });
        if let Some(line) = desired {
            let chart =
                litchi_drawingml::chart::reader::read(result.xml.as_slice(), &Limits::DEFAULT)
                    .map_err(|e| super::parsed(e, "chart part"))?;
            result.xml = line
                .attach(&result.xml, &chart)
                .map_err(|_| unavailable())?;
            litchi_drawingml::chart::reader::read(result.xml.as_slice(), &Limits::DEFAULT)
                .map_err(|_| unavailable())?;
        }
        Ok((result.xml != xml).then_some(result))
    }
}

pub(super) fn check_data(spec: &super::Spec) -> Result<()> {
    if spec.series().len() >= Limits::DEFAULT.max_series
        || spec.series().iter().all(|s| s.values.len() < 2)
        || (spec.variant().kind == Kind::Combo
            && (0..spec.series().len())
                .any(|i| !matches!(spec.series_kind(i), Kind::Column | Kind::Line | Kind::Area)))
    {
        return Err(unsupported(
            KEY,
            "a reference line needs two or more categories and room for one series",
        ));
    }
    Ok(())
}

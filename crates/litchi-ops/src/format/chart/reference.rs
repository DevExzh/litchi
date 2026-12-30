//! A target line is a separate plot. Keep it out of data edits and the
//! embedded workbook and resize it after the data series have changed.
use super::{
    Chart, ChartEdit, Edited, Kind, ReferenceLine, Result, Scalar, Summary, Variant,
    admission::unsupported, invalid, points, series, title_text,
};
use crate::format::chart_attr::get;
use litchi_drawingml::chart::{Limits, edit::ReferenceSlot};
use litchi_drawingml::line::PresetDash;

pub(super) const KEY: &str = "referenceline";

// A free-form second field can also be a label, but never reinterpret
// a recognized theme or system color as text.
fn paint(text: &str) -> Result<Option<super::Argb>> {
    use crate::value::{Base, Color, ColorContext};
    let Ok(color) = Color::parse(text, ColorContext::Drawing) else {
        if text.starts_with('#') {
            return Err(invalid(
                "invalid reference line color, for example #FF0000",
                KEY,
            ));
        }
        return Ok(None);
    };
    if let Base::Rgb(c) = color.base()
        && color.transforms().is_empty()
    {
        let rgb = super::Rgb::new(c.red(), c.green(), c.blue());
        return Ok(Some(
            if !c.is_opaque() || text.trim_start_matches('#').len() == 8 {
                super::Argb::with_alpha(rgb, c.alpha())
            } else {
                super::Argb::opaque(rgb)
            },
        ));
    }
    Err(unsupported(KEY, "a reference line needs a fixed RGB color"))
}

pub(super) fn parse(
    value: Option<Scalar<'_>>,
    variant: Option<Variant>,
) -> Result<Option<Box<ReferenceLine>>> {
    let bad = || {
        invalid(
            "expected a finite reference value, for example 50:FF0000:Goal",
            KEY,
        )
    };
    let Some(Scalar::Text(text)) = value else {
        return Err(bad());
    };
    if text.trim().eq_ignore_ascii_case("none") {
        return Ok(None);
    }
    if text.contains(';') {
        return Err(unsupported(KEY, "a chart can have only one reference line"));
    }
    let mut parts = text.splitn(5, ':').map(str::trim);
    let value = parts
        .next()
        .and_then(|v| v.parse::<f64>().ok())
        .filter(|n| n.is_finite())
        .ok_or_else(bad)?;
    let color = parts.next().unwrap_or_default();
    let third = parts.next().unwrap_or_default();
    let pattern = parts.next().unwrap_or_default();
    let tail = parts.next();
    let dash = if pattern.is_empty() || pattern.eq_ignore_ascii_case("dash") {
        PresetDash::SystemDash
    } else if pattern.eq_ignore_ascii_case("dot") {
        PresetDash::SystemDot
    } else if pattern.eq_ignore_ascii_case("sysdash_dot") {
        PresetDash::SystemDashDot
    } else {
        series::dash(pattern).map_err(|_| {
            invalid(
                "expected a reference line dash such as solid, dash or dot",
                KEY,
            )
        })?
    };
    // A numeric third field is a width only before a known dash or in
    // the long form. The last field may itself contain colons.
    let (width, mut label) = match tail {
        Some(label) => (third, label),
        None if !pattern.is_empty() && third.parse::<f64>().is_ok() => (third, ""),
        None => ("", third),
    };
    let bad_width = || {
        invalid(
            "expected a line width above 0 and at most 100 pt, for example 50:FF0000:2.5:dash:Goal",
            KEY,
        )
    };
    let shorthand = tail.is_none() && width.is_empty();
    let width = if width.is_empty() {
        19_050
    } else {
        let points = width.parse::<f64>().map_err(|_| bad_width())?;
        if !(points > 0. && points <= 100.) {
            return Err(bad_width());
        }
        (points * 12_700.).round().max(1.) as u32
    };
    let red = super::Argb::opaque(super::Rgb::new(255, 0, 0));
    let color = match paint(color)? {
        Some(rgb) => rgb,
        None if color.is_empty() => red,
        None if shorthand => {
            let rgb = if label.is_empty() {
                red
            } else {
                paint(label)?.ok_or_else(|| invalid("expected a reference line color", KEY))?
            };
            label = color;
            rgb
        },
        None => return Err(invalid("expected a reference line color", KEY)),
    };
    if label.chars().any(char::is_control) {
        return Err(invalid(
            "a reference label cannot contain control characters",
            KEY,
        ));
    }
    let label = if label.is_empty() {
        format!("Ref ({value})")
    } else {
        label.to_owned()
    };
    if !variant.is_some_and(|v| {
        !v.three_d && matches!(v.kind, Kind::Column | Kind::Line | Kind::Area | Kind::Combo)
    }) {
        return Err(unsupported(
            KEY,
            "a reference line needs a two-dimensional column, line or area plot",
        ));
    }
    if value.abs() > 1. && variant.is_some_and(|v| v.grouping == super::Grouping::PercentStacked) {
        super::defaults::notice(super::FormatKey::ReferenceLine);
    }
    Ok(Some(Box::new(ReferenceLine {
        value,
        color,
        label,
        width,
        dash,
    })))
}

#[derive(Clone, Debug)]
pub(super) struct Target {
    slot: ReferenceSlot,
    index: u32,
    size: usize,
    value: f64,
    line: Option<ReferenceLine>,
}

#[derive(Debug)]
pub(crate) struct Change {
    source: Option<Box<Target>>,
    next: Option<Box<ReferenceLine>>,
}

pub(super) fn take(chart: &mut Chart) -> std::result::Result<Option<Box<Target>>, ()> {
    let Some(slot) = ReferenceSlot::find(chart).map_err(|_| ())? else {
        return Ok(None);
    };
    let (g, i) = slot.position();
    let groups = &mut chart.plot_area.type_groups;
    let group = groups[g].common_mut();
    let line = group.series.remove(i);
    if group.series.is_empty() {
        groups.remove(g);
    }
    let data = line.values.as_ref().ok_or(())?;
    let value = *data.values.first().ok_or(())?;
    Ok(Some(Box::new(Target {
        slot,
        index: line.index,
        size: data.values.len(),
        value,
        line: read_style(&line, value),
    })))
}

fn read_style(line: &litchi_drawingml::chart::Series, value: f64) -> Option<ReferenceLine> {
    let shape = line.shape_properties.as_ref()?.as_xml();
    Some(ReferenceLine {
        value,
        label: title_text(line.title.as_ref()).unwrap_or_else(|| format!("Ref ({value})")),
        color: points::color(shape, true)?,
        width: match get(shape, "ln", b"w") {
            Some(w) => w.parse().ok()?,
            None => 19_050,
        },
        dash: match get(shape, "ln prstDash", b"val") {
            Some(v) => series::dash(&v).ok()?,
            None if !shape.windows(8).any(|w| w == b"custDash") => PresetDash::Solid,
            None => return None,
        },
    })
}

pub(super) fn display(target: &Target) -> Option<crate::node::Value<'static>> {
    let line = target.line.as_ref()?;
    let dash = match line.dash {
        PresetDash::SystemDash => "dash",
        PresetDash::SystemDot => "dot",
        other => other.as_str(),
    };
    Some(super::text_value(
        if line.width == 19_050 && !line.label.contains(':') && line.label.parse::<f64>().is_err() {
            format!("{}:{}:{}:{dash}", line.value, line.color, line.label)
        } else {
            let width = f64::from(line.width) / 12_700.;
            format!(
                "{}:{}:{width}:{dash}:{}",
                line.value, line.color, line.label
            )
        },
    ))
}

fn unchanged_data(xml: Vec<u8>) -> Edited {
    Edited {
        xml,
        data_changed: false,
        names_changed: false,
        spec: None,
    }
}

impl ChartEdit {
    pub(super) fn set_reference(
        &mut self,
        summary: &Summary,
        variant: Option<Variant>,
        value: Option<Scalar<'_>>,
    ) -> Result<()> {
        let mut next = parse(value, variant)?;
        let unavailable = || {
            unsupported(
                KEY,
                "the reference series is ambiguous or has unsupported formatting",
            )
        };
        let source = summary.reference.as_ref().map_err(|_| unavailable())?;
        if let (Some(old), Some(line)) = (source, &mut next) {
            if summary.series.iter().any(|s| s.index == old.index) {
                return Err(unavailable());
            }
            let previous = old.line.as_ref().ok_or_else(unavailable)?;
            if matches!(
                (previous.dash, line.dash),
                (PresetDash::Dash, PresetDash::SystemDash)
                    | (PresetDash::Dot, PresetDash::SystemDot)
            ) {
                line.dash = previous.dash;
            }
        }
        self.reference = Some(Box::new(Change {
            source: source.clone(),
            next,
        }));
        Ok(())
    }

    pub(crate) fn apply(mut self, xml: Vec<u8>, embedded: bool) -> Result<Option<Edited>> {
        // Edits confined to individual series or the frame leave the line
        // alone, including extra style information retained by Office.
        let local = self.rebuild.is_none()
            && self.categories.is_none()
            && self.series_values.is_empty()
            && self.sources.is_empty()
            && self.formats.iter().all(|(id, _, _)| id.is_some())
            && self.formatting.is_none();
        if local && self.reference.is_none() {
            return self.apply_plain(xml, embedded);
        }
        let key = if self.reference.is_some() {
            KEY
        } else if self.data_replaced {
            "data"
        } else if let Some(&field) = self.requested.first() {
            super::admission::property(field)
        } else if self.rebuild.is_some() {
            "chartType"
        } else if self.categories.is_some() {
            "categories"
        } else {
            "values"
        };
        let unavailable = || {
            unsupported(
                key,
                "the reference line needs two or more categories and a compatible plot",
            )
        };
        let (old, next, remove) = if let Some(change) = self.reference.take() {
            let remove = change.next.is_none();
            (change.source, change.next, remove)
        } else {
            if memchr::memmem::find(&xml, b"lineChart").is_none()
                || memchr::memmem::find(&xml, b"numLit").is_none()
            {
                return self.apply_plain(xml, embedded);
            }
            let Some(old) = Summary::read(&xml)?.reference.map_err(|_| unavailable())? else {
                return self.apply_plain(xml, embedded);
            };
            (Some(old), None, false)
        };
        let mut xml = xml;
        let mut line_changed = false;
        // The line's own literal values and label never edit the embedded workbook.
        if let (Some(target), Some(next)) = (&old, &next)
            && let Some(previous) = &target.line
            && *previous != **next
        {
            let mut change = Self::default();
            let id = target.index;
            if previous.label != next.label {
                change.series_names.push((id, Some(next.label.clone())));
            }
            if previous.value != next.value {
                change
                    .series_values
                    .push((id, vec![next.value; target.size]));
            }
            if previous.color != next.color {
                change.series_colors.push((id, Some(next.color)));
            }
            if previous.width != next.width {
                change
                    .formats
                    .push((Some(id), KEY, super::SeriesFormat::Width(next.width)));
            }
            if previous.dash != next.dash {
                change
                    .formats
                    .push((Some(id), KEY, super::SeriesFormat::Dash(next.dash)));
            }
            let edited = change
                .apply_plain(xml, true)
                .map_err(|e| {
                    if e.code() == crate::Code::InvalidValue {
                        unavailable()
                    } else {
                        e
                    }
                })?
                .ok_or_else(unavailable)?;
            xml = edited.xml;
            line_changed = true;
        }
        if old.is_some() != remove && local {
            let mut changed = if self.is_empty() {
                None
            } else {
                self.apply_plain(xml.clone(), embedded)?
            };
            if line_changed {
                changed.get_or_insert_with(|| unchanged_data(xml));
            }
            return Ok(changed);
        }
        let (plain, saved) = if let Some(target) = &old {
            let (data, saved) = target.slot.split(&xml).map_err(|_| unavailable())?;
            (data, Some(saved))
        } else {
            (xml.clone(), None)
        };
        let mut result = if self.is_empty() {
            None
        } else {
            self.apply_plain(plain.clone(), embedded)?
        }
        .unwrap_or_else(|| unchanged_data(plain));
        if !remove {
            let chart =
                litchi_drawingml::chart::reader::read(result.xml.as_slice(), &Limits::DEFAULT)
                    .map_err(|e| super::parsed(e, "chart part"))?;
            result.xml = match saved {
                Some(original) => {
                    let value = next
                        .as_ref()
                        .map(|t| t.value)
                        .or_else(|| old.as_ref().map(|t| t.value))
                        .ok_or_else(unavailable)?;
                    original.restore(&result.xml, &chart, value)
                },
                None => next.ok_or_else(unavailable)?.attach(&result.xml, &chart),
            }
            .map_err(|_| unavailable())?;
            litchi_drawingml::chart::reader::read(result.xml.as_slice(), &Limits::DEFAULT)
                .map_err(|_| unavailable())?;
        }
        Ok((line_changed || result.xml != xml).then_some(result))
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::format::chart::{Series, Spec};

    #[test]
    fn a_reused_index_does_not_select_the_data_series() {
        let variant = Variant::new(Kind::Column);
        let spec = Spec::new(variant).with_series(Series::new("Actual", vec![2., 4.]));
        let plain = spec.to_xml(None).unwrap();
        let line = parse(Some(Scalar::Text("8")), Some(variant))
            .unwrap()
            .unwrap();
        let xml = String::from_utf8(spec.with_reference_line(*line).to_xml(None).unwrap())
            .unwrap()
            .replace(r#"<c:idx val="1"/>"#, r#"<c:idx val="0"/>"#);
        let summary = Summary::read(xml.as_bytes()).unwrap();
        let mut edit = ChartEdit::default();
        edit.set_reference(&summary, Some(variant), Some(Scalar::Text("none")))
            .unwrap();
        assert_eq!(
            edit.apply(xml.into_bytes(), false).unwrap().unwrap().xml,
            plain
        );
    }
}

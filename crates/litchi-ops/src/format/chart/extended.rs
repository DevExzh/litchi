//! ChartEx shares classic area and title values, including the border grammar.
use super::formatting::{Changes, Field, fill_name, title};
use super::{Edited, Result, Spec, admission, plot, text_value};
use crate::node::Value;
use litchi_drawingml::chart::chartex::Settings;
use litchi_drawingml::chart::edit::formatting::{Area, Formatting};

pub(super) fn axes(spec: &Spec) -> Vec<super::AxisSummary> {
    use super::{AxisSummary, Kind, Role};
    let kind = spec.variant().kind;
    if matches!(kind, Kind::Treemap | Kind::Sunburst) {
        return Vec::new();
    }
    let fixed = spec
        .extended_settings()
        .map_or([false; 2], |s| s.fixed_titles);
    let mut axes = Vec::with_capacity(2);
    axes.push(AxisSummary {
        id: 0,
        role: Role::Category,
        title: spec.category_axis_title().map(str::to_owned),
        fixed_title: fixed[0],
        min: None,
        max: None,
        kind: None,
    });
    if kind != Kind::Funnel {
        axes.push(AxisSummary {
            id: 1,
            role: Role::Value,
            title: spec.value_axis_title().map(str::to_owned),
            fixed_title: fixed[1],
            min: spec.appearance().axis_min,
            max: spec.appearance().axis_max,
            kind: None,
        });
    }
    axes
}

pub(super) fn value(spec: &Spec, field: Field) -> Option<Value<'static>> {
    let settings = spec.extended_settings()?;
    Some(match field {
        Field::ChartFill => text_value(fill_name(settings.chart.fill.as_ref()?)),
        Field::PlotFill => text_value(fill_name(settings.plot.fill.as_ref()?)),
        Field::ChartBorder | Field::PlotBorder => {
            let area = if field == Field::ChartBorder {
                &settings.chart
            } else {
                &settings.plot
            };
            match area.border? {
                None => text_value("none"),
                line => plot::line(Some(line)),
            }
        },
        _ => return title(&settings.text.title, field),
    })
}

/// Name what a rebuilt chart shows differently, beyond its styling.
#[cfg(any(feature = "docx", feature = "pptx"))]
pub(super) fn losses(
    source: &super::Summary,
    rebuilt: &super::Summary,
    xml: &[u8],
    lost: &mut String,
) {
    let (Some(old), Some(new)) = (source.spec(), rebuilt.spec()) else {
        return;
    };
    let header = &xml[..memchr::memmem::find(xml, b"plotArea").unwrap_or(0)];
    if old.title().is_none() && memchr::memmem::find(header, b":title").is_some() {
        lost.push_str(", automatic title");
    }
    let totals = |spec: &Spec| {
        let mut points = spec.appearance().subtotals.clone().unwrap_or_default();
        points.sort_unstable();
        points.dedup();
        points
    };
    if totals(old) != totals(new) {
        lost.push_str(", waterfall subtotals");
    }
    let (a, b) = (old.appearance(), new.appearance());
    if a.bins != b.bins {
        lost.push_str(", histogram bins");
    }
    if a.quartile_method != b.quartile_method {
        lost.push_str(", the quartile method");
    }
    if a.parent_labels != b.parent_labels {
        lost.push_str(", parent label positions");
    }
    // Each further level groups the labels of the one before it.
    let mut rest = xml;
    while let Some(at) = memchr::memmem::find(rest, b"strDim ") {
        rest = &rest[at + 1..];
        let end = memchr::memmem::find(rest, b"strDim>").unwrap_or(rest.len());
        if memchr::memmem::find_iter(&rest[..end], b"lvl ptCount")
            .nth(1)
            .is_some()
        {
            lost.push_str(", parent categories");
            break;
        }
        rest = &rest[end..];
    }
}

pub(super) fn merge(spec: &mut Spec, format: Formatting) {
    fn area(old: &mut Area, change: Area) {
        if change.fill.is_some() {
            old.fill = change.fill;
        }
        if let Some(mut border) = change.border {
            if let Some(line) = &mut border {
                line.dash = line.dash.or(old.border.flatten().and_then(|b| b.dash));
            }
            old.border = Some(border);
        }
    }
    let settings = spec.extended_settings_mut();
    area(&mut settings.chart, format.chart);
    area(&mut settings.plot, format.plot);
    let title = &mut settings.text.title;
    let font = format.title;
    if font.name.is_some() {
        title.name = font.name;
    }
    title.size = font.size.or(title.size);
    title.bold = font.bold.or(title.bold);
    title.color = font.color.or(title.color);
}

impl super::ChartEdit {
    // Keep header-only edits independent of the plot. Office, for example,
    // writes sunbursts without either axis and with multiple category levels.
    pub(super) fn header(&mut self, xml: &[u8], old: &Spec) -> Result<Option<Edited>> {
        let mut next = None;
        if let Some(title) = self.title.take()
            && (title.as_deref() != old.title()
                || old.extended_settings().is_some_and(|s| s.stale_title))
        {
            next = Some(
                Settings::patch_title(xml, title.as_deref()).map_err(|e| match e {
                    litchi_drawingml::Error::Invalid(_) => admission::unsupported(
                        "title",
                        "the title is linked or has multiple text runs. Edit it in Office first",
                    ),
                    _ => super::native(e, "title"),
                })?,
            );
        }
        if let Some(legend) = self.legend.take()
            && legend != old.legend()
        {
            next = Some(
                Settings::patch_legend(next.as_deref().unwrap_or(xml), legend)
                    .map_err(|e| super::native(e, "legend"))?,
            );
        }
        Ok(next.map(|xml| Edited {
            xml,
            data_changed: false,
            names_changed: false,
            spec: None,
        }))
    }
}

/// Excel parts can carry formula caches and extension records the authoring
/// model does not own. Keep each equal field's original XML spelling too.
pub(super) fn patch(
    xml: &[u8],
    original: &Spec,
    spec: &Spec,
    refused: Option<&'static str>,
    reason: Option<&'static str>,
    change: Option<Box<Changes>>,
) -> Result<Option<Edited>> {
    let mut axes = None;
    if original != spec {
        if let Some(key) = refused {
            return Err(admission::cannot_rebuild(key));
        }
        if let Some(old) = original.extended_settings()
            && old.linked_axis_without_run
            && spec
                .extended_text()
                .is_some_and(|t| t.axis != old.text.axis)
        {
            return Err(admission::unsupported(
                "axisFont",
                "the linked axis title has no text run to style. Set its text in Office first",
            ));
        }
        let key = if original.category_axis_title() != spec.category_axis_title() {
            "catTitle"
        } else if original.value_axis_title() != spec.value_axis_title() {
            "axisTitle"
        } else {
            reason.unwrap_or("axis")
        };
        let next = spec
            .patch_extended_axes(xml, original)
            .map_err(|e| match e {
                litchi_drawingml::Error::Invalid(message) => {
                    super::Error::new(super::Code::UnsupportedProperty, message)
                        .with_property_wire(key)
                },
                _ => super::native(e, key),
            })?;
        if next != xml {
            axes = Some(Edited {
                xml: next,
                names_changed: false,
                data_changed: false,
                spec: None,
            });
        }
    }
    let Some(mut change) = change else {
        return Ok(axes);
    };
    let property = change.property();
    let f = &mut change.format;
    if let Some(old) = original.extended_settings() {
        old.retain_area_changes(&mut f.chart, &mut f.plot);
        let title = &old.text.title;
        if f.title.name == title.name {
            f.title.name = None;
        }
        if f.title.bold == title.bold {
            f.title.bold = None;
        }
        if f.title.color == title.color {
            f.title.color = None;
        }
        if f.title.size == title.size {
            f.title.size = None;
        }
    }
    if *f == Formatting::default() {
        return Ok(axes);
    }
    let source = axes.as_ref().map_or(xml, |edited| edited.xml.as_slice());
    let next = Settings::patch_areas_and_title(source, &f.chart, &f.plot, &f.title).map_err(
        |e| match e {
            litchi_drawingml::Error::Invalid(_) => admission::cannot_rebuild(property),
            _ => super::native(e, property),
        },
    )?;
    Ok((next != xml).then_some(Edited {
        xml: next,
        names_changed: false,
        data_changed: false,
        spec: None,
    }))
}

pub(super) fn check_visibility(keys: &[super::FormatKey]) -> Result<()> {
    use super::{FormatKey::Axis, axis::Key};
    let mut assigned = 0;
    for &key in keys {
        let mask = match key {
            Axis(Key::AxisVisible) => 3,
            Axis(Key::CatAxisVisible) => 1,
            Axis(Key::ValAxisVisible) => 2,
            _ => continue,
        };
        if assigned & mask != 0 {
            return Err(admission::unsupported(
                admission::property(key),
                "set axisVisible or set the individual axis switches",
            ));
        }
        assigned |= mask;
    }
    Ok(())
}

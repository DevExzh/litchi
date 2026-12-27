//! ChartEx shares classic area and title values, including the border grammar.
use super::formatting::{Changes, Field, fill_name, title};
use super::{Edited, Result, Spec, admission, plot, text_value};
use crate::node::Value;
use litchi_drawingml::chart::chartex::Settings;
use litchi_drawingml::chart::edit::formatting::{Area, Formatting};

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

/// Excel parts can carry formula caches and extension records the authoring
/// model does not own. Keep each equal field's original XML spelling too.
pub(super) fn patch(
    xml: &[u8],
    original: &Spec,
    change: Option<Box<Changes>>,
) -> Result<Option<Edited>> {
    let Some(mut change) = change else {
        return Ok(None);
    };
    let property = change.property();
    let f = &mut change.format;
    if let Some(old) = original.extended_settings() {
        for (area, before) in [(&mut f.chart, &old.chart), (&mut f.plot, &old.plot)] {
            if area.fill == before.fill {
                area.fill = None;
            }
            if area.border == before.border {
                area.border = None;
            }
        }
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
        return Ok(None);
    }
    let next =
        Settings::patch_areas_and_title(xml, &f.chart, &f.plot, &f.title).map_err(|e| match e {
            litchi_drawingml::Error::Invalid(_) => admission::cannot_rebuild(property),
            _ => super::native(e, property),
        })?;
    Ok((next != xml).then_some(Edited {
        xml: next,
        names_changed: false,
        data_changed: false,
        spec: None,
    }))
}

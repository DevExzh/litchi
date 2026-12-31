//! Rebuild the chart from the same properties the host will accept on add.
//! Compare with the defaults of that particular plot before adding overrides.
use super::{AddProps, FormatKey, SeriesField, Summary, defaults::Notices, dotted_key};
use crate::{Key, Props};
use litchi_drawingml::chart::{authoring::Binding, edit::apply_axis_changes};

pub(crate) struct Embedded {
    pub(crate) props: Props<'static>,
    pub(crate) exact: bool,
    pub(crate) bytes: usize,
}

pub(crate) fn embedded(
    xml: &[u8],
    mut props: Props<'static>,
    input: fn(&Props<'_>) -> crate::Result<AddProps>,
) -> Option<Embedded> {
    let source = Summary::read(xml).ok()?;
    let kind = source.variant?.kind;
    props.push(Key::wire("chartType"), source.chart_type()?);
    props.push(Key::wire("legend"), super::legend_name(source.legend));
    if let Some(title) = &source.title {
        let title = match source.series.as_slice() {
            [one]
                if source.header.automatic_title
                    && title.is_empty()
                    && source.chart.as_ref().is_some_and(|c| !c.auto_title_deleted)
                    && (source.series_value(0, "nameRef").is_none()
                        || source
                            .header
                            .series_names
                            .iter()
                            .any(|(i, _)| *i == one.index)) =>
            {
                one.name.as_ref().unwrap_or(title)
            },
            _ => title,
        };
        props.push(Key::wire("title"), title.clone());
    }
    source.dump_titles(&mut props);
    if let Some(labels) = source.categories() {
        let text = labels.join(",");
        if super::parse_list(&text, "categories").ok()? != labels {
            return None;
        }
        props.push(Key::wire("categories"), text);
    }
    if source.series.len() > super::NUMBERED_SERIES.len() {
        return None;
    }
    let first = source.series.first()?;
    for (i, series) in source.series.iter().enumerate() {
        if series.categories != first.categories || series.values.is_empty() {
            return None;
        }
        if let Some(name) = &series.name {
            props.push(
                Key::wire(dotted_key(i + 1, SeriesField::Name)),
                name.clone(),
            );
        }
        props.push(
            Key::wire(dotted_key(i + 1, SeriesField::Values)),
            super::join_values(&series.values),
        );
    }
    for (key, name) in [
        (FormatKey::ComboTypes, "comboTypes"),
        (FormatKey::ReferenceLine, "referenceline"),
    ] {
        if let Some(value) = source.format(key) {
            props.push(Key::wire(name), value.to_string());
        }
    }
    if source
        .spec()
        .is_some_and(|s| s.secondary_axis_ids().is_some())
    {
        let mut secondary = Vec::new();
        for i in 0..source.series.len() {
            if matches!(
                source.series_value(i, "secondaryAxis"),
                Some(crate::node::Value::Bool(true))
            ) {
                secondary.push((i + 1).to_string());
            }
        }
        props.push(Key::wire("secondaryAxis"), secondary.join(","));
    }
    source.dump_rule(&mut props);
    let build = |props: &Props<'_>| {
        let _notices = Notices::begin();
        let (spec, axes, format) = input(props).ok()?.into_chart().ok()?;
        let xml = spec
            .with_binding(Binding::sheet("Sheet1"))
            .to_xml(Some("rId1"))
            .ok()?;
        let xml = apply_axis_changes(xml, &axes).ok()?;
        match format {
            Some(f) => f.format.apply(&xml).ok(),
            None => Some(xml),
        }
    };
    let mut built = build(&props)?;
    if built != xml
        && let Some(name) = super::preset::candidate(&source)
    {
        props.push(Key::wire("preset"), name);
        if let Some(candidate) = build(&props).filter(|chart| chart == xml) {
            built = candidate;
        } else {
            props.retain(&mut |k, _| k != "preset");
        }
    }
    if built != xml {
        // Office omits a blank cell's point. The ordinary chart reader
        // projects only stored values, while add takes a dense list.
        if !source.extended && !dense_caches(xml)? {
            return None;
        }
        let plain = Summary::read(&built).ok()?;
        source.differences(&plain, xml, &mut props);
        built = build(&props)?;
    }
    let bytes = built.len();
    Some(Embedded {
        props,
        exact: kind.matches_rebuild(xml, &built),
        bytes,
    })
}

/// Only inspect a chart that did not match its reconstruction. Check both
/// ends of every literal and reference cache, including scatter coordinates.
fn dense_caches(xml: &[u8]) -> Option<bool> {
    use quick_xml::events::Event;
    let mut reader = quick_xml::Reader::from_reader(xml);
    reader.config_mut().expand_empty_elements = true;
    let mut points = 0;
    let mut count = None;
    loop {
        match reader.read_event().ok()? {
            Event::Start(tag) => {
                let number = |name: &[u8]| {
                    let attr = tag.try_get_attribute(name).ok()??;
                    std::str::from_utf8(&attr.value).ok()?.parse::<usize>().ok()
                };
                match tag.local_name().as_ref() {
                    b"ptCount" => count = Some(number(b"val")?),
                    b"pt" => {
                        if number(b"idx")? != points {
                            return Some(false);
                        }
                        points += 1;
                    },
                    b"multiLvlStrCache" => return Some(false),
                    _ => {},
                }
            },
            Event::End(tag)
                if matches!(
                    tag.local_name().as_ref(),
                    b"numCache" | b"strCache" | b"numLit" | b"strLit"
                ) =>
            {
                if count.take().is_some_and(|n| n != points) {
                    return Some(false);
                }
                points = 0;
            },
            Event::Eof => return Some(true),
            _ => {},
        }
    }
}

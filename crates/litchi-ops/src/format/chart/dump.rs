//! Rebuild the chart from the same properties the host will accept on add.
//! Compare with the defaults of that particular plot before adding overrides.
use super::{AddProps, FormatKey, SeriesField, Summary, defaults::Notices, dotted_key};
use crate::{Key, Props};
use litchi_drawingml::chart::{authoring::Binding, edit::apply_axis_changes};

pub(crate) struct Embedded {
    pub(crate) props: Props<'static>,
    pub(crate) omitted: Option<String>,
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
    let mut omitted = None;
    if built != xml {
        // Office omits a blank cell's point. The ordinary chart reader
        // projects only stored values, while add takes a dense list.
        if !source.extended && !dense_caches(xml)? {
            return None;
        }
        let plain = Summary::read(&built).ok()?;
        source.differences(&plain, xml, &mut props);
        omitted = Some(source.series_styles(xml, &mut props));
        built = build(&props)?;
        if kind.matches_rebuild(xml, &built) {
            omitted = None;
        } else if source.extended
            && let Some(text) = &mut omitted
        {
            super::extended::losses(&source, &Summary::read(&built).ok()?, xml, text);
        }
    }
    let bytes = built.len();
    Some(Embedded {
        props,
        omitted,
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

impl Summary {
    // Promote uniform series labels and list settings that add cannot reproduce.
    fn series_styles(&self, xml: &[u8], props: &mut Props<'static>) -> String {
        let mut lost = String::new();
        let Some(chart) = &self.chart else {
            return lost;
        };
        if self.header.automatic_title
            && props
                .get(Key::wire("title"))
                .is_none_or(|v| v.as_text() == Some(""))
        {
            lost.push_str(", automatic title");
        }
        if chart
            .legend
            .as_ref()
            .is_some_and(|l| l.entries.iter().any(|e| e.deleted))
        {
            lost.push_str(", hidden legend entries");
        }
        if chart.plot_area.axes.iter().any(|a| {
            a.common().orientation.xml_value() == "maxMin"
                && (self
                    .axis(super::Role::Value)
                    .is_none_or(|value| value.id != a.axis_id())
                    || props.get(Key::wire("axisOrientation")).is_none())
        }) {
            lost.push_str(", reversed axis settings");
        }
        if memchr::memmem::find(xml, b"schemeClr").is_some() {
            lost.push_str(", theme colors");
        }
        let mut uniform = None;
        let mut mixed = false;
        let mut custom = false;
        let mut series_labels = false;
        let rule = super::SeriesFormat::color_rule(chart);
        let mut manual = false;
        for g in &chart.plot_area.type_groups {
            let group = g.common();
            for s in &group.series {
                series_labels |= s.data_labels.is_some();
                let mut flags = super::Labels::default();
                if let Some(l) = s
                    .data_labels
                    .as_ref()
                    .or(group.data_labels.as_ref())
                    .filter(|l| !l.deleted)
                {
                    custom |= !l.labels.is_empty() || l.show_bubble_size || l.show_legend_key;
                    flags.value = l.show_value;
                    flags.percent = l.show_percent;
                    flags.category = l.show_category_name;
                    flags.series = l.show_series_name;
                }
                mixed |= uniform.replace(flags).is_some_and(|before| before != flags);
                if let Some(super::SeriesFormat::ColorRule(t, lo, hi)) = rule
                    && let Some(values) = &s.values
                {
                    for point in &s.data_points {
                        if let Some(shape) = &point.shape_properties
                            && let Some(x) = values.values.get(point.index as usize)
                            && super::points::color(shape.as_xml(), false)
                                != Some(if *x < t { lo } else { hi })
                        {
                            manual = true;
                        }
                    }
                }
            }
        }
        if series_labels {
            props.retain(&mut |name, _| name != "dataLabels");
            if !mixed
                && let Some(flags) = uniform
                && flags != super::Labels::default()
            {
                props.push(Key::wire("dataLabels"), super::label_names(flags));
            }
        }
        if mixed || custom {
            lost.push_str(", data labels or custom label text");
        }
        if manual {
            lost.push_str(", manual point colors overridden by the color rule");
        }
        lost
    }
}

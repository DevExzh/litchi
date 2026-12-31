//! Project only plot settings that differ from the selected family's defaults.
use super::{FormatKey, SeriesField, Summary, dotted_key};
use crate::{Key, Props};

impl Summary {
    pub(crate) fn dump_titles(&self, props: &mut Props<'static>) {
        for (role, key) in [
            (super::Role::Category, "catTitle"),
            (super::Role::Value, "axisTitle"),
        ] {
            if let Some(title) = self.axis(role).and_then(|axis| axis.title.as_ref()) {
                props.push(Key::wire(key), title.clone());
            }
        }
    }

    pub(crate) fn differences(&self, plain: &Self, xml: &[u8], props: &mut Props<'static>) {
        let separate_fill =
            memchr::memmem::find(xml, b"<c:dPt>").is_some() && self.dump_point_style(props);
        let numbered = self.series.len() <= 3
            && (0..self.series.len()).any(|i| self.series_value(i, "marker").is_some());
        for &(key, spec) in &super::FORMAT_PROPS {
            if !spec.access.get
                || (matches!(key,FormatKey::Detail(i) if i<24 && i%4==0)
                    && props.get(Key::wire("colorrule")).is_some())
                || (spec.name == "lineWidth" && props.get(Key::wire("seriesOutline")).is_some())
                || (numbered && spec.name == "markerSize" && self.automatic_size())
                || (numbered && matches!(spec.name, "marker" | "showMarker" | "showMarkers"))
                || (!numbered && spec.name.starts_with("series") && spec.name.ends_with(".marker"))
                || (key == FormatKey::Colors && (separate_fill || self.individual_slices(xml)))
                || matches!(
                    spec.name,
                    "plotLayout" | "titleLayout" | "legendLayout" | "plotArea.layoutTarget"
                )
                || props.get(Key::wire(spec.name)).is_some()
            {
                continue;
            }
            if let Some(value) = self.format(key)
                && plain.format(key).as_ref() != Some(&value)
            {
                props.push(Key::wire(spec.name), value.to_string());
            }
        }
        self.finish_point_dump(xml, props);
        for (i, s) in self
            .series
            .iter()
            .enumerate()
            .take(super::NUMBERED_SERIES.len())
        {
            if !(i == 0 && separate_fill)
                && let Some(color) = &s.color
                && plain.series.get(i).and_then(|s| s.color.as_ref()) != Some(color)
            {
                props.push(
                    Key::wire(dotted_key(i + 1, SeriesField::Color)),
                    color.clone(),
                );
            }
        }
    }
}

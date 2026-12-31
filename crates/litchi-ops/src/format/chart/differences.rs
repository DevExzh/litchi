//! Project only plot settings that differ from the selected family's defaults.
use super::{FormatKey, SeriesField, Summary, dotted_key, formatting::Field};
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

    fn axis_styles(&self, props: &mut Props<'static>) {
        use litchi_drawingml::chart::edit::formatting::Font;
        let Some(chart) = &self.chart else {
            return;
        };
        let axis = |role| {
            let id = self.axis(role)?.id;
            chart
                .plot_area
                .axes
                .iter()
                .find(|a| a.axis_id() == id)
                .map(|a| a.common())
        };
        let Some(value) = axis(super::Role::Value) else {
            return;
        };
        for (name, style) in [
            ("gridlines", &value.major_gridlines),
            ("minorGridlines", &value.minor_gridlines),
        ] {
            if let Some(stroke) = style.as_ref().and_then(|s| s.stroke()) {
                let text = super::plot::line(Some(Some(stroke))).to_string();
                if super::gridline(&text, name).is_ok() {
                    props.push(Key::wire(name), text);
                }
            }
        }
        if let Some(font) = value.text_properties.as_ref().and_then(Font::read)
            && axis(super::Role::Category)
                .and_then(|a| a.text_properties.as_ref())
                .and_then(Font::read)
                .as_ref()
                == Some(&font)
            && let Some(text) = super::formatting::font_value(&font)
            && let Some(name) = text.as_str()
            && super::axis::parse(super::axis::Key::AxisFont, Some(super::Scalar::Text(name)))
                .is_ok()
        {
            props.push(Key::wire("axisFont"), text.to_string());
        }
    }

    pub(crate) fn differences(&self, plain: &Self, xml: &[u8], props: &mut Props<'static>) {
        self.axis_styles(props);
        let separate_fill =
            memchr::memmem::find(xml, b"<c:dPt>").is_some() && self.dump_point_style(props);
        let numbered = self.series.len() <= 3
            && (0..self.series.len()).any(|i| self.series_value(i, "marker").is_some());
        for &(key, spec) in &super::FORMAT_PROPS {
            if !spec.access.get
                || (super::points::fill(key) && props.get(Key::wire("colorrule")).is_some())
                || (key == FormatKey::LineWidth && props.get(Key::wire("seriesOutline")).is_some())
                || (numbered && key == FormatKey::MarkerSize && self.automatic_size())
                || (numbered
                    && matches!(
                        key,
                        FormatKey::Marker | FormatKey::ShowMarkers | FormatKey::Series(1)
                    ))
                || (!numbered && matches!(key, FormatKey::Detail(i) if i >= super::points::SERIES))
                || (key == FormatKey::Colors && (separate_fill || self.individual_slices(xml)))
                || matches!(
                    key,
                    FormatKey::Formatting(
                        Field::PlotLayout
                            | Field::TitleLayout
                            | Field::LegendLayout
                            | Field::PlotTarget
                    )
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

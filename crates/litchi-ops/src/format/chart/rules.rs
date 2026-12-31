//! Conditional fills affect the column and bar groups, never a line in a combo.
use super::{
    FormatKey, Kind, Scalar, SeriesFormat, Summary, Variant, admission::unsupported, invalid,
};

pub(super) const KEY: &str = "colorrule";

pub(super) fn clear(value: Option<Scalar<'_>>) -> bool {
    value.is_none()
        || matches!(value,Some(Scalar::Text(s)) if s.trim().eq_ignore_ascii_case("none"))
}

pub(super) fn edit(
    summary: &Summary,
    value: Option<Scalar<'_>>,
    variant: Option<Variant>,
) -> crate::Result<Option<SeriesFormat>> {
    if !clear(value) {
        return parse(value, variant).map(Some);
    }
    let Some(chart) = summary.chart.as_deref() else {
        return Ok(None);
    };
    if let Some(SeriesFormat::ColorRule(t, a, b)) = SeriesFormat::color_rule(chart) {
        return Ok(Some(SeriesFormat::ClearColorRule(t, a, b)));
    }
    if chart.extension_list.as_ref().is_some_and(|list| {
        memchr::memmem::find(list.as_xml(), b"urn:litchi:chart:colorRule").is_some()
    }) {
        return Err(unsupported(
            KEY,
            "the stored color rule is ambiguous or damaged",
        ));
    }
    Ok(None)
}

pub(super) fn parse(
    value: Option<Scalar<'_>>,
    variant: Option<Variant>,
) -> crate::Result<SeriesFormat> {
    let bad = || {
        invalid(
            "expected a finite threshold and two colors, for example 0:FF0000:00AA00",
            KEY,
        )
    };
    let Some(Scalar::Text(text)) = value else {
        return Err(bad());
    };
    let mut parts = text.split(':').map(str::trim);
    let threshold = parts
        .next()
        .and_then(|v| v.parse::<f64>().ok())
        .filter(|v| v.is_finite())
        .ok_or_else(bad)?;
    let color = |s| super::reference::paint(s, KEY)?.ok_or_else(bad);
    let below = color(parts.next().ok_or_else(bad)?)?;
    let above = color(parts.next().ok_or_else(bad)?)?;
    if parts.next().is_some() {
        return Err(bad());
    }
    if !variant.is_some_and(|v| matches!(v.kind, Kind::Column | Kind::Bar | Kind::Combo)) {
        return Err(unsupported(
            KEY,
            "color rules require columns or bars with cached values",
        ));
    }
    Ok(SeriesFormat::ColorRule(threshold, below, above))
}

pub(super) fn conflicts(requested: &[FormatKey], key: FormatKey) -> crate::Result<()> {
    let point = super::points::fill;
    if (key == FormatKey::ColorRule && requested.iter().copied().any(point))
        || (point(key) && requested.contains(&FormatKey::ColorRule))
    {
        return Err(crate::Error::new(
            crate::Code::InvalidArgument,
            "a color rule and an explicit point fill address the same point",
        )
        .with_property_wire(super::admission::property(key)));
    }
    Ok(())
}

impl Summary {
    pub(crate) fn dump_rule(&self, props: &mut crate::Props<'static>) -> bool {
        let Some(SeriesFormat::ColorRule(t, a, b)) =
            self.chart.as_deref().and_then(SeriesFormat::color_rule)
        else {
            return false;
        };
        props.push(crate::Key::wire(KEY), format!("{t}:{a}:{b}"));
        true
    }
}

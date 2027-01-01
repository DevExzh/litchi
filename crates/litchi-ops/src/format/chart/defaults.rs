//! Some chart-wide defaults have historically been accepted on every family.
//! Report chart warnings to the command channel without re-reading a chart after
//! each edit. Direct library edits have no warning channel.
use super::{Appearance, FormatKey, Kind, MarkerStyle, RadarStyle, Spec, Variant};
use std::cell::Cell;

/// Admit the requested type before interpreting its defaults. Preserve
/// the input order of explicit keys and fill in preset defaults last.
pub(crate) fn type_first<'p, 'a>(
    props: &'p crate::Props<'a>,
) -> impl Iterator<Item = (&'p crate::Key<'a>, &'p crate::PropValue<'a>)> {
    let is_type = |key: &crate::Key<'_>| {
        key.eq_ignore_ascii_case("chartType") || key.eq_ignore_ascii_case("type")
    };
    props
        .iter()
        .filter(move |(k, _)| is_type(k))
        .chain(
            props
                .iter()
                .filter(move |(k, _)| !is_type(k) && !super::preset::is_key(k.as_str())),
        )
        .chain(
            props
                .iter()
                .filter(|(k, _)| super::preset::is_key(k.as_str())),
        )
}

const DEFAULTS: [FormatKey; 7] = [
    FormatKey::Marker,
    FormatKey::ShowMarkers,
    FormatKey::MarkerSize,
    FormatKey::LineWidth,
    FormatKey::Smooth,
    FormatKey::ScatterStyle,
    FormatKey::ReferenceLine,
];

thread_local! {
    // One bit per option, scoped to a single isolated command attempt.
    static UNUSED: Cell<Option<u16>> = const { Cell::new(None) };
}

const WORD_PREVIEW: u16 = 1 << DEFAULTS.len();
const SLIDE_PREVIEW: u16 = WORD_PREVIEW << 1;

/// Only warn for the edited chart's compatibility picture, never for
/// unrelated pictures on the same slide or in the same paragraph.
#[cfg(any(feature = "pptx", feature = "docx"))]
pub(crate) fn preview(xml: &[u8], id: &str, format: litchi_core::FileFormat) {
    use quick_xml::events::Event;
    let Some(mask) = UNUSED.get() else { return };
    if memchr::memmem::find(xml, b"Fallback").is_none() {
        return;
    }
    let mut reader = quick_xml::Reader::from_reader(xml);
    let mut stack = Vec::new();
    while let Ok(event) = reader.read_event() {
        match event {
            Event::Start(t) if t.local_name().as_ref() == b"AlternateContent" => stack.push(false),
            Event::End(t) if t.local_name().as_ref() == b"AlternateContent" => {
                stack.pop();
            },
            Event::Start(t)
                if t.local_name().as_ref() == b"Fallback" && stack.last() == Some(&true) =>
            {
                let bit = if format == litchi_core::FileFormat::Docx {
                    WORD_PREVIEW
                } else {
                    SLIDE_PREVIEW
                };
                UNUSED.set(Some(mask | bit));
                return;
            },
            Event::Start(t) | Event::Empty(t) if t.local_name().as_ref() == b"chart" => {
                if let Some(found) = stack.last_mut() {
                    *found |= t.attributes().flatten().any(|a| {
                        a.key.local_name().as_ref() == b"id" && a.value.as_ref() == id.as_bytes()
                    });
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
}

pub(crate) struct Notices(Option<u16>);

impl Notices {
    pub(crate) fn begin() -> Self {
        Self(UNUSED.replace(Some(0)))
    }

    // A duplicate refusal ends this attempt. Keep it distinct from an
    // unsupported key, where retrying any assignment would fail again.
    pub(crate) fn duplicate() {
        if UNUSED.get().is_some() {
            UNUSED.set(Some(u16::MAX));
        }
    }

    pub(crate) fn is_duplicate() -> bool {
        UNUSED.get() == Some(u16::MAX)
    }

    // A target stretching the scale is a visible line, not an ignored setting.
    #[cfg(any(feature = "xlsx", feature = "xlsb"))]
    pub(crate) fn ignored(&self) -> bool {
        UNUSED
            .get()
            .is_some_and(|mask| mask & !bit(FormatKey::ReferenceLine) != 0)
    }

    pub(crate) fn collect(
        &self,
        props: Option<&crate::Props<'_>>,
        index: usize,
    ) -> Box<[crate::Error]> {
        let mut warnings = Vec::new();
        self.append(props, index, &mut warnings);
        warnings.into_boxed_slice()
    }

    pub(crate) fn append(
        &self,
        props: Option<&crate::Props<'_>>,
        index: usize,
        warnings: &mut Vec<crate::Error>,
    ) {
        let Some(mut mask) = UNUSED.get().filter(|m| *m != 0) else {
            return;
        };
        if mask & (WORD_PREVIEW | SLIDE_PREVIEW) != 0 {
            let format = if mask & WORD_PREVIEW != 0 {
                litchi_core::FileFormat::Docx
            } else {
                litchi_core::FileFormat::Pptx
            };
            warnings.push(crate::Error::new(crate::Code::StalePreview,
                "the extended chart changed but its fallback picture is outdated. Open and save the file in Office to refresh it").with_format(format).with_item(index));
        }
        let Some(props) = props else { return };
        // Report each setting once, using its final spelling.
        let start = warnings.len();
        for (key, _) in props.as_slice().iter().rev() {
            if let Some(i) = super::format_index(key.as_str())
                && mask & bit(super::FORMAT_PROPS[i].0) != 0
            {
                mask &= !bit(super::FORMAT_PROPS[i].0);
                warnings.push(
                    crate::Error::new(
                        crate::Code::UnsupportedProperty,
                        if super::FORMAT_PROPS[i].0 == FormatKey::ReferenceLine {
                            "the reference line stretches the percentage axis. Use 0.5 for 50%"
                        } else {
                            "the chart type ignores this formatting option"
                        },
                    )
                    .with_property_wire(key.as_str())
                    .with_item(index),
                );
            }
        }
        warnings[start..].reverse();
    }
}

impl Drop for Notices {
    fn drop(&mut self) {
        UNUSED.set(self.0);
    }
}

fn bit(key: FormatKey) -> u16 {
    DEFAULTS
        .iter()
        .position(|k| *k == key)
        .map_or(0, |i| 1 << i)
}

pub(super) fn applies(key: FormatKey, kind: Kind) -> bool {
    match key {
        FormatKey::Marker
        | FormatKey::MarkerSize
        | FormatKey::LineWidth
        | FormatKey::ShowMarkers => matches!(kind, Kind::Line | Kind::Scatter | Kind::Radar),
        FormatKey::Smooth => matches!(kind, Kind::Line | Kind::Scatter),
        FormatKey::ScatterStyle => kind == Kind::Scatter,
        _ => true,
    }
}

pub(super) fn ignored(key: FormatKey, a: &Appearance) {
    if matches!(key, FormatKey::Marker) && a.marker == Some(MarkerStyle::None)
        || key == FormatKey::Smooth && a.smooth == Some(false)
    {
        return;
    }
    notice(key);
}

pub(super) fn notice(key: FormatKey) {
    if let Some(mask) = UNUSED.get() {
        UNUSED.set(Some(mask | bit(key)));
    }
}

/// The add writer builds series lines only for lined groups. The set
/// editor can also change an existing series outline on other groups.
pub(super) fn check_add(spec: &Spec, keys: &[FormatKey]) {
    let Variant { kind, .. } = spec.variant();
    for &key in keys {
        if bit(key) == 0 {
            continue;
        }
        let accepts = |k| {
            applies(key, k)
                && !(key == FormatKey::LineWidth
                    && k == Kind::Radar
                    && spec.appearance().radar_style == Some(RadarStyle::Filled))
        };
        let supported = if kind == Kind::Combo {
            (0..spec.series().len()).any(|i| accepts(spec.series_kind(i)))
        } else {
            accepts(kind)
        };
        if !supported {
            ignored(key, spec.appearance());
        }
    }
}

pub(super) fn skip_show(kind: Kind, value: Option<super::Scalar<'_>>) -> bool {
    if kind == Kind::Combo || applies(FormatKey::ShowMarkers, kind) {
        return false;
    }
    if matches!(value, Some(super::Scalar::Bool(true))) {
        notice(FormatKey::ShowMarkers);
    }
    true
}

pub(super) fn skip_set(
    variant: Option<Variant>,
    key: FormatKey,
    value: Option<super::Scalar<'_>>,
) -> super::Result<bool> {
    use FormatKey as F;
    let Some(v) = variant else {
        return Ok(false);
    };
    let kind = v.kind;
    if matches!(key, F::Gridlines | F::MinorGridlines)
        && matches!(
            kind,
            Kind::Pie | Kind::Doughnut | Kind::Treemap | Kind::Sunburst | Kind::Funnel
        )
        && let Some(super::Scalar::Text(text)) = value
    {
        return Ok(super::gridline(text, super::admission::property(key))?.is_none());
    }
    if key == F::VaryColors
        && kind.is_extended()
        && matches!(value, Some(super::Scalar::Bool(false)))
    {
        return Ok(true);
    }
    if key == F::LineWidth && !kind.is_extended() {
        return Ok(false);
    }
    if kind == Kind::Combo && key != F::ScatterStyle
        || applies(key, kind) && !(key == F::Smooth && v.three_d)
    {
        return Ok(false);
    }
    if key == F::ShowMarkers {
        return Ok(skip_show(kind, value));
    }
    let mut props = super::AddProps::default();
    props.format(key, value)?;
    let a = &props.appearance;
    if a.marker_size.is_some_and(|n| !(2..=72).contains(&n))
        || a.line_width.is_some_and(|n| !(0.0..=1584.0).contains(&n))
    {
        return Err(super::invalid(
            "chart size is outside its range",
            super::admission::property(key),
        ));
    }
    if key == F::Smooth && kind == Kind::Line && v.three_d && a.smooth == Some(true) {
        return Err(super::admission::unsupported(
            super::admission::property(key),
            "this chart cannot store that property",
        ));
    }
    ignored(key, a);
    Ok(true)
}

#[derive(Debug, Default)]
pub(crate) struct Markers(Option<bool>);

impl Markers {
    pub(super) fn assign(
        &mut self,
        key: FormatKey,
        value: Option<super::Scalar<'_>>,
    ) -> super::Result<()> {
        use super::Scalar;
        let visible = match (key, value) {
            (FormatKey::Marker, Some(Scalar::Text(s) | Scalar::Token(s))) => !s
                .split(':')
                .next()
                .unwrap_or_default()
                .trim()
                .eq_ignore_ascii_case("none"),
            (FormatKey::ShowMarkers | FormatKey::Series(1), Some(Scalar::Bool(on))) => on,
            _ => return Ok(()),
        };
        if self.0.replace(visible).is_some_and(|old| old != visible) {
            return Err(super::admission::unsupported(
                super::admission::property(key),
                "the marker settings disagree about visibility",
            ));
        }
        Ok(())
    }
}

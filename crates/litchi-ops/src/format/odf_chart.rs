//! Properties of an existing packaged ODF chart. Each write targets the
//! embedded content part. The host owns selection and package publication.

use crate::node::{Value, spec::PropSpec};
use crate::props::Props;
use crate::raw::{
    Action,
    xpath::{self, Document},
};
use crate::registry::{Access, Entry, Operation};
use crate::value::{
    Base, ColorContext, Length, LengthSpec, Scalar,
    ValueType::{self, Bool, Int, Number, Text},
};
use crate::{Code, Error, Result};
use litchi_odf_common::{
    XmlStreamLimits,
    chart::{self, Element, Kind},
    namespace as ns,
};

#[derive(Copy, Clone, PartialEq, Eq)]
enum Key {
    Title,
    Legend,
    CatTitle,
    AxisTitle,
    Font,
    Size,
    Bold,
    Color,
    Min,
    Max,
    Major,
    Minor,
    Log,
    Orientation,
    Visible,
    Grid,
    MinorGrid,
    Gap,
    Overlap,
    ChartType,
    SeriesCount,
    Role, // Last key, used to size the settings array.
}
use Key::*;

const fn spec(k: Key, name: &'static str, ty: ValueType) -> PropSpec {
    let mut p = PropSpec::new(name, ty);
    p.access.set = !matches!(k, Role | ChartType | SeriesCount);
    p.admission.clear = matches!(k, Title | AxisTitle | CatTitle);
    p
}

macro_rules! properties {
    ($props:ident,$keys:ident; $($k:ident $name:literal $ty:expr),+ $(,)?) => {
        pub(crate) static $props: &[PropSpec] = &[$(spec($k,$name,$ty)),+];
        static $keys: &[Key] = &[$($k),+];
    }
}
properties!(CHART,CHART_KEYS;
    Title "title" Text, Legend "legend" Text, CatTitle "catTitle" Text, AxisTitle "axisTitle" Text,
    Font "title.font" Text, Size "title.size" ValueType::Length(LengthSpec::FONT_SIZE),
    Bold "title.bold" Bool, Color "title.color" ValueType::Color(ColorContext::Drawing),
    Min "axisMin" Number, Max "axisMax" Number, Major "majorUnit" Number, Minor "minorUnit" Number,
    Log "logBase" Number, Orientation "axisOrientation" Text, Visible "axisVisible" Bool,
    Grid "gridlines" Text, MinorGrid "minorGridlines" Text, Gap "gapWidth" Int, Overlap "overlap" Int,
    SeriesCount "seriesCount" Int, ChartType "chartType" Text,
);
properties!(AXIS, AXIS_KEYS;
    Role "role" Text, AxisTitle "title" Text, Min "min" Number, Max "max" Number, Major "majorUnit" Number,
    Minor "minorUnit" Number, Log "logBase" Number, Visible "visible" Bool, Grid "majorGridlines" Bool,
    MinorGrid "minorGridlines" Bool, Orientation "axisOrientation" Text,
);

macro_rules! chart_path {
    ($suffix:literal) => {
        concat!(
            "/office:document-content/office:body/office:chart/chart:chart",
            $suffix
        )
    };
}
mod style;

use style::{set_title, style_value, writable_style, writable_title_style};

const ROOT: &str = chart_path!("");
const STYLES: &str = "/office:document-content/office:automatic-styles";
const TITLE: &str = chart_path!("/chart:title");
const LEGEND: &str = chart_path!("/chart:legend");
const PLOT: &str = chart_path!("/chart:plot-area");

#[inline(never)]
fn axis_path(index: usize) -> String {
    format!("{PLOT}/chart:axis[{}]", index + 1)
}

// Public spelling, ODF position, accepted aliases.
static LEGENDS: [(&str, &str, &str); 6] = [
    ("none", "", "false|none|hidden|hide|off"),
    ("bottom", "bottom", "true|bottom|b|show"),
    ("top", "top", "top|t"),
    ("left", "start", "left|l"),
    ("right", "end", "right|r"),
    ("topRight", "top-end", "topRight|tr"),
];

#[cold]
fn unsupported(reason: &'static str) -> Error {
    Error::new(Code::UnsupportedCapability, reason)
}

#[cold]
fn invalid() -> Error {
    Error::new(Code::InvalidValue, "invalid chart property value")
}

impl Key {
    #[inline(never)]
    fn attribute(self) -> &'static str {
        match self {
            Color => "fo:color",
            Min => "chart:minimum",
            Max => "chart:maximum",
            Major => "chart:interval-major",
            Minor => "chart:interval-minor-divisor",
            Log => "chart:logarithmic",
            Orientation => "chart:reverse-direction",
            Visible => "chart:visible",
            Gap => "chart:gap-width",
            Overlap => "chart:overlap",
            _ => "",
        }
    }
}

// All aliases use the same case-insensitive comparison, without
// allocating normalized strings for the individual options.
#[inline(never)]
fn accepts(text: &str, aliases: &str) -> bool {
    aliases.split('|').any(|a| a.eq_ignore_ascii_case(text))
}

#[inline(never)]
fn encode(key: Key, scalar: Option<Scalar<'_>>) -> Result<String> {
    let Some(s) = scalar else {
        return Ok(String::new());
    };
    let v = s.to_string();
    if v.len() > 4 * 1024 * 1024 {
        return Err(invalid());
    }
    let t = v.trim();
    let is = |aliases| accepts(t, aliases);
    Ok(match key {
        Title | CatTitle | AxisTitle if !v.chars().any(char::is_control) => v,
        Font if !t.is_empty() && t.len() <= 255 && !t.chars().any(char::is_control) => t.to_owned(),
        Size => match s {
            Scalar::Length(n) if (1.0..=4000.).contains(&n.points()) => format!("{}pt", n.points()),
            _ => return Err(invalid()),
        },
        Bold => if matches!(s, Scalar::Bool(true)) {
            "bold"
        } else {
            "normal"
        }
        .into(),
        Color => match s {
            Scalar::Color(c)
                if matches!(c.base(), Base::Rgb(v) if v.is_opaque())
                    && c.transforms().is_empty() =>
            {
                v
            },
            _ => return Err(unsupported("ODF chart text requires an opaque RGB color")),
        },
        Legend => LEGENDS
            .iter()
            .find(|entry| is(entry.2))
            .ok_or_else(invalid)?
            .1
            .into(),
        Orientation if is("minMax|false") => "false".into(),
        Orientation if is("maxMin|true") => "true".into(),
        Log if is("false|no|none|linear") => "false".into(),
        Log if is("true|yes|log") => "true".into(),
        Log => match t.parse::<f64>() {
            Ok(10.) => "true".into(),
            Ok(2.0..=1000.0) => return Err(unsupported("ODF logarithmic axes use base 10")),
            _ => return Err(invalid()),
        },
        Grid | MinorGrid if is("true|show") => "true".into(),
        Grid | MinorGrid if is("false|hide|none") => "false".into(),
        Grid | MinorGrid => return Err(unsupported("use true or false for ODF gridlines")),
        Min | Max | Visible | SeriesCount | ChartType => v,
        Gap if matches!(s, Scalar::Int(0..=500)) => v,
        Overlap if matches!(s, Scalar::Int(-100..=100)) => v,
        Major | Minor if t.parse::<f64>().is_ok_and(|n| n > 0.) => v,
        _ => return Err(invalid()),
    })
}

// Undo a one-ulp division error when the interval is a short decimal.
// Leave non-terminating fractions and very small intervals at full precision.
fn decimal_step(step: f64) -> f64 {
    let mut scale = 1.;
    while scale <= 1e15 {
        let scaled = step * scale;
        let nearest = scaled.round();
        if scaled.abs() >= 1e15 {
            break;
        }
        if (scaled - nearest).abs() <= scaled.abs() * f64::EPSILON {
            return nearest / scale;
        }
        scale *= 10.;
    }
    step
}

fn keys(axis: Option<usize>) -> (&'static [PropSpec], &'static [Key]) {
    if axis.is_some() {
        (AXIS, AXIS_KEYS)
    } else {
        (CHART, CHART_KEYS)
    }
}

// Use the same namespace and grid defaults for reads and writes.
#[inline(never)]
fn chart_attr<'a>(element: &'a Element, name: &str) -> Option<&'a str> {
    element.attribute(Some(ns::CHARTNS), name)
}

#[inline(never)]
fn child(element: &Element, kind: Kind) -> Option<&Element> {
    element.children_of_kind(kind).next()
}

#[inline(never)]
fn grid_index(axis: &Element, class: &str) -> Option<usize> {
    axis.children_of_kind(Kind::Grid)
        .position(|g| chart_attr(g, "class").unwrap_or("major") == class)
}

pub(crate) struct Model {
    root: Element,
    axes: Vec<&'static str>,
}

impl Model {
    pub(crate) fn read(xml: &str, limits: XmlStreamLimits) -> Result<Self> {
        let root = chart::read(xml, limits)?;
        let mut y = false;
        let mut axes = Vec::new();
        if let Some(plot) = root.plot_area() {
            for axis in plot.axes() {
                axes.push(match chart_attr(axis.element(), "dimension") {
                    Some("x") => "category",
                    Some("y") if !y => {
                        y = true;
                        "value"
                    },
                    Some("y") => "value2",
                    _ => "series",
                });
            }
        }
        Ok(Self { root, axes })
    }

    pub(crate) fn axes(&self) -> &[&'static str] {
        &self.axes
    }

    #[inline(never)]
    fn target(&self, axis: Option<usize>, k: Key) -> Option<usize> {
        axis.or_else(|| {
            self.axes
                .iter()
                .position(|&role| role == if k == CatTitle { "category" } else { "value" })
        })
    }

    #[inline(never)]
    fn element(&self, axis: Option<usize>, k: Key) -> Option<&Element> {
        match k {
            Title | Font | Size | Bold | Color => child(&self.root, Kind::Title),
            Legend => child(&self.root, Kind::Legend),
            ChartType | SeriesCount => Some(self.root.plot_area()?.element()),
            _ => Some(
                self.root
                    .plot_area()?
                    .axes()
                    .nth(self.target(axis, k)?)?
                    .element(),
            ),
        }
    }
    #[inline(never)]
    pub(crate) fn values(
        &self,
        xml: &str,
        axis: Option<usize>,
    ) -> Result<Vec<Option<Value<'static>>>> {
        let doc = Document::parse(xml.as_bytes())?;
        Ok(keys(axis)
            .1
            .iter()
            .map(|&k| self.value(&doc, axis, k))
            .collect())
    }

    fn chart_type(&self, doc: &Document<'_>, plot: &Element) -> Option<String> {
        use chart::ChartClassKind as Class;
        use litchi_drawingml::chart::authoring::{Grouping, Kind as Family, Variant};
        let style =
            style::style(doc, plot).and_then(|(_, i)| doc.child(i, "style:chart-properties"));
        let flag =
            |key| matches!(doc.attribute(style?, key).as_deref(), Some("true" | "1")).then_some(());
        let kind = match self.root.chart_class().ok()?.kind() {
            Class::Bar
                if self.root.plot_area()?.series().any(|s| {
                    s.element()
                        .chart_class()
                        .is_ok_and(|c| c.kind() == Class::Line)
                }) =>
            {
                Family::Combo
            },
            Class::Bar if flag("chart:vertical").is_some() => Family::Bar,
            Class::Bar => Family::Column,
            Class::Line => Family::Line,
            Class::Area => Family::Area,
            Class::Circle => Family::Pie,
            Class::Ring => Family::Doughnut,
            Class::Radar => Family::Radar,
            Class::Scatter => Family::Scatter,
            Class::Bubble => Family::Bubble,
            Class::Stock => Family::Stock,
            _ => return None,
        };
        let grouping = if flag("chart:percentage").is_some() {
            Grouping::PercentStacked
        } else if flag("chart:stacked").is_some() {
            Grouping::Stacked
        } else {
            Grouping::Standard
        };
        let variant = Variant {
            kind,
            grouping,
            three_d: flag("chart:three-dimensional").is_some(),
        };
        variant
            .is_valid()
            .then(|| crate::format::chart::variant_name(variant))
    }

    fn value(&self, doc: &Document<'_>, axis: Option<usize>, k: Key) -> Option<Value<'static>> {
        let el = self.element(axis, k);
        if k == Legend {
            let position = el
                .and_then(|e| chart_attr(e, "legend-position"))
                .unwrap_or(if el.is_some() { "end" } else { "" });
            return Some(LEGENDS.iter().find(|pair| pair.1 == position)?.0.into());
        }
        let el = el?;
        let attr = |key| style_value(doc, el, key);
        let flag = |key| attr(key).is_some_and(|s| s == "true" || s == "1");
        Some(match k {
            ChartType => self.chart_type(doc, el)?.into(),
            SeriesCount => Value::Int(self.root.plot_area()?.series().count() as i64),
            Role => self.axes[axis?].into(),
            Title => el.all_text().into(),
            AxisTitle | CatTitle => child(el, Kind::Title)?.all_text().into(),
            Grid | MinorGrid => {
                let show = grid_index(el, if k == Grid { "major" } else { "minor" }).is_some();
                if axis.is_some() {
                    Value::Bool(show)
                } else {
                    show.to_string().into()
                }
            },
            Orientation => if flag(k) { "maxMin" } else { "minMax" }.into(),
            Log if flag(k) => Value::number(10.)?,
            Log | Legend => return None,
            Visible => {
                let visible =
                    |e| !matches!(style_value(doc, e, Visible).as_deref(), Some("false" | "0"));
                let value = visible(el);
                if axis.is_none() && visible(self.element(None, CatTitle)?) != value {
                    return None;
                }
                Value::Bool(value)
            },
            Bold => Value::Bool(matches!(
                attr(k).as_deref(),
                Some("bold" | "700" | "800" | "900")
            )),
            Font => attr(k)?.trim_matches('\'').to_string().into(),
            Size => Value::Length(Length::parse(&attr(k)?).ok()?),
            Color => {
                Value::Color(crate::value::Color::parse(&attr(k)?, ColorContext::Drawing).ok()?)
            },
            Gap | Overlap => Value::Int(attr(k)?.parse().ok()?),
            Minor => {
                let step = attr(Major)?.parse::<f64>().ok()? / attr(k)?.parse::<f64>().ok()?;
                Value::number(decimal_step(step))?
            },
            _ => Value::number(attr(k)?.parse().ok()?)?,
        })
    }
}

#[inline(never)]
fn change(xml: &mut Vec<u8>, path: &str, action: Action, fragment: &str) -> Result<()> {
    change_count(xml, path, action, fragment, 1)
}

#[inline(never)]
fn change_count(
    xml: &mut Vec<u8>,
    path: &str,
    action: Action,
    fragment: &str,
    expected: usize,
) -> Result<()> {
    let (updated, count) = xpath::edit(xml, path, action, Some(fragment))?;
    if count != expected
        || updated.len() > litchi_odf_common::package::edit::MAX_CONTENT_REPLACEMENT_BYTES
    {
        return Err(unsupported(
            "unexpected chart element count or XML size limit exceeded",
        ));
    }
    *xml = updated;
    Ok(())
}

// Keep the XPath assignment and escaping in a single place for all
// property groups and style references.
#[inline(never)]
fn set_attribute(
    xml: &mut Vec<u8>,
    path: &str,
    key: &str,
    value: &str,
    targets: usize,
) -> Result<()> {
    change_count(
        xml,
        path,
        Action::SetAttr,
        &[key, "=", value].concat(),
        targets,
    )
}

fn set_legend(xml: &mut Vec<u8>, elem: Option<&Element>, v: &str) -> Result<()> {
    if v.is_empty() {
        if elem.is_some() {
            change(xml, LEGEND, Action::Remove, "")?
        }
    } else if elem.is_none() {
        change(
            xml,
            PLOT,
            Action::InsertBefore,
            &format!(
                r#"<chart:legend chart:legend-position="{v}" style:legend-expansion="balanced"/>"#
            ),
        )?;
    } else {
        if v == "top-end" && elem.is_some_and(|e| chart_attr(e, "legend-align").is_some()) {
            return Err(unsupported(
                "topRight conflicts with the existing legend alignment",
            ));
        }
        set_attribute(xml, LEGEND, "chart:legend-position", v, 1)?;
    }
    Ok(())
}

// Chart and axis projections use different wire names and table orders.
// Resolve these once, then compare and validate by the shared property key.
#[derive(Default)]
struct Setting<'a> {
    name: &'static str,
    original: Option<&'a Value<'a>>,
    change: Option<String>,
}

impl Setting<'_> {
    fn changed(&self) -> bool {
        self.change.is_some()
    }

    #[inline(never)]
    fn number(&self) -> Option<f64> {
        match (&self.change, self.original) {
            (Some(v), _) => v.parse().ok(),
            (_, Some(Value::Number(n))) => Some(*n),
            _ => None,
        }
    }
}

type Settings<'a> = [Setting<'a>; Role as usize + 1];

#[inline(never)]
fn admit<'a>(
    settings: &mut Settings<'a>,
    doc: &Document<'_>,
    title: Option<&Element>,
    axis: Option<usize>,
    props: &Props<'_>,
    values: &'a [Option<Value<'a>>],
) -> Result<()> {
    let (table, fields) = keys(axis);
    for ((&key, spec), old) in fields.iter().zip(table).zip(values) {
        let slot = &mut settings[key as usize];
        slot.name = spec.name;
        slot.original = old.as_ref();
    }
    for (name, value) in props.iter() {
        let name = name.as_str();
        let name = if name.eq_ignore_ascii_case("htitle") {
            "catTitle"
        } else if name.eq_ignore_ascii_case("vtitle") {
            "axisTitle"
        } else {
            name
        };
        let (&key, &spec) = fields
            .iter()
            .zip(table)
            .find(|(_, p)| p.name.eq_ignore_ascii_case(name))
            .ok_or_else(|| {
                Error::new(Code::UnsupportedProperty, "unknown ODF chart property")
                    .with_property_wire(name.to_owned())
            })?;
        let mut entry = Entry::read(spec);
        // A caller can send back a complete read projection. Admit a
        // read-only chart field only as a check of the original value.
        let projection = matches!(key, ChartType | SeriesCount);
        if entry.spec.access.set || projection {
            entry.access = Access::Set(key);
        }
        if key == Log {
            entry.spec.ty = ValueType::Scalar;
        }
        entry.clear = entry.spec.admission.clear;
        let next = entry.prepare(Operation::Set, value, encode)?;
        let slot = &mut settings[key as usize];
        if projection && slot.original.is_none_or(|old| old.to_string() != next) {
            return Err(
                Error::new(Code::UnsupportedProperty, "the chart field is read-only")
                    .with_property_wire(name.to_owned()),
            );
        }
        if slot.change.replace(next).is_some() {
            return Err(
                Error::new(Code::InvalidArgument, "duplicate chart property")
                    .with_property_wire(spec.name),
            );
        }
    }
    // Compare the whole request against the immutable read projection.
    // Duplicate detection has already run, including for aliases.
    let mut replacing = false;
    let mut new_script = false;
    for &key in fields {
        let slot = &settings[key as usize];
        let Some(next) = slot.change.as_ref() else {
            continue;
        };
        if matches!(key, Font | Size | Bold | Color) {
            // A new title can change scripts. An explicitly requested font
            // must then apply to the new text even if the old font matched.
            if !replacing {
                style::check_runs(title).map_err(|e| e.with_property_wire(slot.name))?;
            } else if new_script && key != Color {
                continue;
            }
        }
        if let Some(old) = slot.original
            && encode(key, Some(old.as_scalar())).as_ref().ok() == Some(next)
        {
            // The other scripts of a mixed title can still differ.
            let text = &settings[Title as usize];
            if matches!(key, Size | Bold)
                && let Some(title) = title
                && let Some(text) = text
                    .change
                    .as_deref()
                    .or_else(|| text.original.and_then(Value::as_str))
                && !style::uniform(doc, title, text, key)
            {
                continue;
            }
            settings[key as usize].change = None;
        } else if key == Title {
            replacing = true;
            new_script = Some(style::script(next))
                != slot.original.and_then(Value::as_str).map(style::script);
        }
    }
    let min = &settings[Min as usize];
    let max = &settings[Max as usize];
    let log = &settings[Log as usize];
    if let Some(field) = [min, max, log].into_iter().find(|s| s.changed()) {
        let logarithmic = log
            .change
            .as_deref()
            .map_or(log.original.is_some(), |v| v == "true");
        let (a, b) = (min.number(), max.number());
        if a.zip(b).is_some_and(|(a, b)| a >= b) {
            return Err(Error::new(
                Code::InvalidValue,
                "the axis minimum must be below its maximum",
            )
            .with_property_wire(field.name));
        }
        if logarithmic && a.or(b).is_some_and(|n| n <= 0.) {
            return Err(
                Error::new(Code::InvalidValue, "logarithmic bounds must be positive")
                    .with_property_wire(field.name),
            );
        }
    }
    let major = &settings[Major as usize];
    let minor = &settings[Minor as usize];
    // ODF stores a count of subdivisions. Preserve the reported interval
    // when just the major step changes, even if minorUnit was supplied too.
    if (major.changed() || minor.changed())
        && let Some(step) = minor.number()
    {
        let unit = major.number().ok_or_else(|| {
            unsupported("minorUnit needs an explicit majorUnit").with_property_wire("minorUnit")
        })?;
        let n = unit / step;
        if !(1.0..=f64::from(i32::MAX)).contains(&n)
            || (n.round() - n).abs() > f64::EPSILON * n * 2.0
        {
            let property = if minor.changed() {
                "minorUnit"
            } else {
                "majorUnit"
            };
            return Err(unsupported(
                "minorUnit must divide majorUnit into a whole number of intervals",
            )
            .with_property_wire(property));
        }
        settings[Minor as usize].change = Some(n.round().to_string());
    }
    Ok(())
}

impl Model {
    pub(crate) fn edit(
        &self,
        source: &str,
        axis: Option<usize>,
        props: &Props<'_>,
        values: &[Option<Value<'_>>],
    ) -> Result<Option<String>> {
        let (_, fields) = keys(axis);
        let mut settings = Settings::default();
        let doc = Document::parse(source.as_bytes())?;
        admit(
            &mut settings,
            &doc,
            self.element(None, Title),
            axis,
            props,
            values,
        )?;
        let Some(first) = fields
            .iter()
            .map(|&k| &settings[k as usize])
            .find(|s| s.changed())
        else {
            return Ok(None);
        };
        if !doc.canonical_prefixes(&[
            ("chart", ns::CHARTNS),
            ("office", ns::OFFICENS),
            ("style", ns::STYLENS),
            ("text", ns::TEXTNS),
            ("fo", ns::FONS),
        ]) {
            return Err(
                unsupported("the chart rebinds a required ODF namespace prefix")
                    .with_property_wire(first.name),
            );
        }
        let mut draft = Draft {
            xml: source.as_bytes().to_vec(),
            title: settings[Title as usize].change.as_deref(),
            title_style: None,
            value_style: None,
        };
        for &k in fields {
            let slot = &settings[k as usize];
            if let Some(value) = &slot.change {
                self.apply(&mut draft, axis, k, value)
                    .map_err(|error| error.with_property_wire(slot.name))?;
            }
        }
        String::from_utf8(draft.xml)
            .map(Some)
            .map_err(|_| invalid())
    }

    #[inline(never)]
    fn apply(&self, draft: &mut Draft<'_>, axis: Option<usize>, k: Key, v: &str) -> Result<()> {
        let elem = self.element(axis, k);
        let title = matches!(k, Font | Size | Bold | Color);
        let target = self.target(axis, k);
        let path = || {
            target
                .map(axis_path)
                .ok_or_else(|| unsupported("the chart has no matching axis"))
        };
        match k {
            Title => set_title(&mut draft.xml, ROOT, None, elem, v)?,
            CatTitle | AxisTitle => set_title(
                &mut draft.xml,
                &path()?,
                target,
                elem.and_then(|e| child(e, Kind::Title)),
                v,
            )?,
            Legend => set_legend(&mut draft.xml, elem, v)?,
            Grid | MinorGrid => {
                let class = if k == Grid { "major" } else { "minor" };
                let grids = elem.ok_or_else(|| unsupported("gridlines need an axis"))?;
                match (grid_index(grids, class), v) {
                    (Some(i), "false") => {
                        // Removing the major grid may have moved the minor grid.
                        let selector = if k == MinorGrid {
                            "@chart:class='minor'".to_owned()
                        } else {
                            (i + 1).to_string()
                        };
                        change(
                            &mut draft.xml,
                            &format!("{}/chart:grid[{selector}]", path()?),
                            Action::Remove,
                            "",
                        )?;
                    },
                    (None, "true") => change(
                        &mut draft.xml,
                        &path()?,
                        Action::Append,
                        &format!(r#"<chart:grid chart:class="{class}"/>"#),
                    )?,
                    _ => {},
                }
            },
            _ => {
                let slot = if title {
                    &mut draft.title_style
                } else {
                    &mut draft.value_style
                };
                if !title {
                    if matches!(k, Gap | Overlap)
                        && chart_attr(&self.root, "class") != Some("chart:bar")
                    {
                        return Err(unsupported("bar spacing requires a bar chart"));
                    }
                    if !matches!(k, Visible | Orientation)
                        && target.is_some_and(|t| self.axes[t] == "category")
                    {
                        return Err(unsupported("a category axis has no numeric scale"));
                    }
                }
                let style = match slot {
                    Some(style) => style,
                    None => {
                        let resolved = if title {
                            writable_title_style(&mut draft.xml, elem, draft.title, k)
                        } else {
                            writable_style(&mut draft.xml, &path()?, elem, k, 1)
                        };
                        slot.insert(resolved?)
                    },
                };
                if let Some(attributes) = style::script_attributes(k) {
                    for attr in attributes {
                        set_attribute(&mut draft.xml, style, attr, v, 1)?;
                    }
                } else {
                    set_attribute(&mut draft.xml, style, k.attribute(), v, 1)?;
                }
                if k == Visible && axis.is_none() {
                    let i = self
                        .target(None, CatTitle)
                        .ok_or_else(|| unsupported("the chart has no category axis"))?;
                    let other = writable_style(
                        &mut draft.xml,
                        &axis_path(i),
                        self.element(None, CatTitle),
                        k,
                        1,
                    )?;
                    set_attribute(&mut draft.xml, &other, k.attribute(), v, 1)?;
                }
            },
        }
        Ok(())
    }
}

// Reuse each resolved style for all assignments to its owner in this set.
struct Draft<'a> {
    xml: Vec<u8>,
    title: Option<&'a str>,
    title_style: Option<String>,
    value_style: Option<String>,
}

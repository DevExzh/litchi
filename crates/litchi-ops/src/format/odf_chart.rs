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
    Role,
}
use Key::*;

const fn spec(k: Key, name: &'static str, ty: ValueType) -> PropSpec {
    let mut p = PropSpec::new(name, ty);
    p.access.set = !matches!(k, Role);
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
const ROOT: &str = chart_path!("");
const STYLES: &str = "/office:document-content/office:automatic-styles";
const TITLE: &str = chart_path!("/chart:title");
const LEGEND: &str = chart_path!("/chart:legend");
const PLOT: &str = chart_path!("/chart:plot-area");

#[inline(never)]
fn axis_path(index: usize) -> String {
    format!("{PLOT}/chart:axis[{}]", index + 1)
}

static LEGENDS: [(&str, &str); 6] = [
    ("none", ""),
    ("bottom", "bottom"),
    ("top", "top"),
    ("left", "start"),
    ("right", "end"),
    ("topRight", "top-end"),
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
    fn attribute(self) -> &'static str {
        match self {
            Font => "fo:font-family",
            Size => "fo:font-size",
            Bold => "fo:font-weight",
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

fn encode(key: Key, scalar: Option<Scalar<'_>>) -> Result<String> {
    let Some(s) = scalar else {
        return Ok(String::new());
    };
    let v = s.to_string();
    if v.len() > 4 * 1024 * 1024 {
        return Err(invalid());
    }
    let t = v.trim();
    let lower = if matches!(key, Legend | Orientation | Log | Grid | MinorGrid) {
        t.to_ascii_lowercase()
    } else {
        String::new()
    };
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
        Legend => LEGENDS[match lower.as_str() {
            "false" | "none" | "hidden" | "hide" | "off" => 0,
            "true" | "bottom" | "b" | "show" => 1,
            "top" | "t" => 2,
            "left" | "l" => 3,
            "right" | "r" => 4,
            "topright" | "tr" => 5,
            _ => return Err(invalid()),
        }]
        .1
        .into(),
        Orientation => match lower.as_str() {
            "minmax" | "false" => "false",
            "maxmin" | "true" => "true",
            _ => return Err(invalid()),
        }
        .into(),
        Log => match lower.as_str() {
            "false" | "no" | "none" | "linear" => "false",
            "true" | "yes" | "log" => "true",
            _ => match t.parse::<f64>() {
                Ok(10.) => "true",
                Ok(2.0..=1000.0) => return Err(unsupported("ODF logarithmic axes use base 10")),
                _ => return Err(invalid()),
            },
        }
        .into(),
        Grid | MinorGrid => match lower.as_str() {
            "true" | "show" => "true",
            "false" | "hide" | "none" => "false",
            _ => return Err(unsupported("use true or false for ODF gridlines")),
        }
        .into(),
        Min | Max | Visible => v,
        Gap if matches!(s, Scalar::Int(0..=500)) => v,
        Overlap if matches!(s, Scalar::Int(-100..=100)) => v,
        Major | Minor if t.parse::<f64>().is_ok_and(|n| n > 0.) => v,
        _ => return Err(invalid()),
    })
}

fn keys(axis: Option<usize>) -> (&'static [PropSpec], &'static [Key]) {
    if axis.is_some() {
        (AXIS, AXIS_KEYS)
    } else {
        (CHART, CHART_KEYS)
    }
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
                axes.push(
                    match axis.element().attribute(Some(ns::CHARTNS), "dimension") {
                        Some("x") => "category",
                        Some("y") if !y => {
                            y = true;
                            "value"
                        },
                        Some("y") => "value2",
                        _ => "series",
                    },
                );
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
            Title | Font | Size | Bold | Color => self.root.children_of_kind(Kind::Title).next(),
            Legend => self.root.children_of_kind(Kind::Legend).next(),
            _ => Some(
                self.root
                    .plot_area()?
                    .axes()
                    .nth(self.target(axis, k)?)?
                    .element(),
            ),
        }
    }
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

    fn value(&self, doc: &Document<'_>, axis: Option<usize>, k: Key) -> Option<Value<'static>> {
        let el = self.element(axis, k);
        if k == Legend {
            let position = el
                .and_then(|e| e.attribute(Some(ns::CHARTNS), "legend-position"))
                .unwrap_or(if el.is_some() { "end" } else { "" });
            return Some(LEGENDS.iter().find(|pair| pair.1 == position)?.0.into());
        }
        let el = el?;
        let grid = |name| {
            el.children_of_kind(Kind::Grid)
                .any(|g| g.attribute(Some(ns::CHARTNS), "class").unwrap_or("major") == name)
        };
        let attr = |key| style_value(doc, el, key);
        let flag = |key| attr(key).is_some_and(|s| s == "true" || s == "1");
        Some(match k {
            Role => self.axes[axis?].into(),
            Title => el.all_text().into(),
            AxisTitle | CatTitle => el.children_of_kind(Kind::Title).next()?.all_text().into(),
            Grid | MinorGrid => {
                let show = grid(if k == Grid { "major" } else { "minor" });
                if axis.is_some() {
                    Value::Bool(show)
                } else {
                    show.to_string().into()
                }
            },
            Orientation => if flag(k) { "maxMin" } else { "minMax" }.into(),
            Log if flag(k) => Value::number(10.)?,
            Log | Legend => return None,
            Visible => Value::Bool(!matches!(attr(k).as_deref(), Some("false" | "0"))),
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
                Value::number(attr(Major)?.parse::<f64>().ok()? / attr(k)?.parse::<f64>().ok()?)?
            },
            _ => Value::number(attr(k)?.parse().ok()?)?,
        })
    }
}

fn span(title: &Element) -> Option<&Element> {
    let paragraph = title.children().first()?;
    let run = paragraph.children().first()?;
    (run.namespace_uri() == Some(ns::TEXTNS) && run.local_name() == "span").then_some(run)
}

fn style_ref(el: &Element) -> Option<&str> {
    let namespace = if el.namespace_uri() == Some(ns::TEXTNS) {
        ns::TEXTNS
    } else {
        ns::CHARTNS
    };
    el.attribute(Some(namespace), "style-name")
}

fn style(doc: &Document<'_>, el: &Element) -> Option<(usize, usize)> {
    let name = style_ref(el)?;
    let family = if el.namespace_uri() == Some(ns::TEXTNS) {
        "text"
    } else {
        "chart"
    };
    let auto = doc.child(0, "office:automatic-styles")?;
    doc.children(auto, "style:style")
        .enumerate()
        .find(|&(_, id)| {
            doc.attribute(id, "style:name").as_deref() == Some(name)
                && doc.attribute(id, "style:family").as_deref() == Some(family)
        })
}

fn group(key: Key) -> &'static str {
    if matches!(key, Font | Size | Bold | Color) {
        "style:text-properties"
    } else {
        "style:chart-properties"
    }
}

#[inline(never)]
fn style_value(doc: &Document<'_>, el: &Element, key: Key) -> Option<String> {
    for owner in span(el).into_iter().chain(std::iter::once(el)) {
        let Some((_, id)) = style(doc, owner) else {
            continue;
        };
        let Some(props) = doc.child(id, group(key)) else {
            continue;
        };
        if let Some(value) = doc.attribute(props, key.attribute()) {
            return Some(value);
        }
        if key == Font
            && let Some(name) = doc.attribute(props, "style:font-name")
        {
            return Some(name);
        }
    }
    None
}

#[inline(never)]
fn change(xml: &mut Vec<u8>, path: &str, action: Action, fragment: &str) -> Result<()> {
    change_count(xml, path, action, fragment, 1)
}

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
        if v == "top-end"
            && elem.is_some_and(|e| e.attribute(Some(ns::CHARTNS), "legend-align").is_some())
        {
            return Err(unsupported(
                "topRight conflicts with the existing legend alignment",
            ));
        }
        set_attribute(xml, LEGEND, "chart:legend-position", v, 1)?;
    }
    Ok(())
}

fn set_title(
    xml: &mut Vec<u8>,
    parent: &str,
    axis: Option<usize>,
    existing: Option<&Element>,
    text: &str,
) -> Result<()> {
    let path = || [parent, "/chart:title"].concat();
    if text.is_empty() {
        if existing.is_some() {
            change(xml, &path(), Action::Remove, "")?
        }
        return Ok(());
    }
    if existing.is_some_and(|e| e.attribute(Some(ns::TABLENS), "cell-range").is_some()) {
        return Err(unsupported("this title is linked to a cell range"));
    }
    // CDATA keeps whitespace between escaped characters through the
    // fragment splicer's indentation removal.
    let text = text.replace("]]>", "]]]]><![CDATA[>");
    let text = ["<![CDATA[", &text, "]]>"].concat();
    if let Some(title) = existing
        && !title.children().is_empty()
    {
        if title.children().len() != 1 {
            return Err(unsupported("a chart title must have a single paragraph"));
        }
        *xml = Document::parse(xml)?
            .title_text(axis, &text)
            .ok_or_else(|| unsupported("the title has no text paragraph"))?;
        return Ok(());
    }
    if existing.is_none() {
        change(
            xml,
            parent,
            Action::Prepend,
            &["<chart:title><text:p>", &text, "</text:p></chart:title>"].concat(),
        )
    } else {
        change(
            xml,
            &path(),
            Action::Append,
            &["<text:p>", &text, "</text:p>"].concat(),
        )
    }
}

// Prefer the current style's ordinal. Producer names are data, never XPath.
fn writable_style(
    xml: &mut Vec<u8>,
    owner: &str,
    source: Option<&Element>,
    key: Key,
    targets: usize,
) -> Result<String> {
    let doc = Document::parse(xml)?;
    let auto = doc.child(0, "office:automatic-styles");
    let old = source.and_then(|e| style(&doc, e));
    let name = source.and_then(style_ref);
    let attr = if source.is_some_and(|e| e.namespace_uri() == Some(ns::TEXTNS)) {
        "text:style-name"
    } else {
        "chart:style-name"
    };
    let has_group = old.is_some_and(|(_, i)| doc.child(i, group(key)).is_some());
    let ordinal = if let (Some((pos, _)), Some(n)) = (old, name)
        && !doc.shared_style(attr, n, targets)
    {
        pos + 1
    } else {
        let copy = match old {
            Some((_, i)) => std::str::from_utf8(doc.fragment(i))
                .map_err(|_| invalid())?
                .to_owned(),
            None if name.is_some() => {
                return Err(unsupported("the referenced automatic style is missing"));
            },
            None => r#"<style:style style:family="chart"/>"#.to_owned(),
        };
        if copy.contains("xml:id") {
            return Err(unsupported("cannot copy an XML ID from a shared style"));
        }
        let ordinal = auto.map_or(1, |a| doc.children(a, "style:style").count() + 1);
        let mut number = ordinal;
        let name = loop {
            let name = format!("lc{number}");
            if !auto.is_some_and(|a| {
                doc.children(a, "style:style")
                    .any(|i| doc.attribute(i, "style:name").as_deref() == Some(&name))
            }) {
                break name;
            }
            number += 1;
        };
        if auto.is_none() {
            change(
                xml,
                "/office:document-content/office:body",
                Action::InsertBefore,
                "<office:automatic-styles/>",
            )?;
        }
        change(xml, STYLES, Action::Append, &copy)?;
        set_attribute(
            xml,
            "/office:document-content/office:automatic-styles/style:style[last()]",
            "style:name",
            &name,
            1,
        )?;
        set_attribute(xml, owner, attr, &name, targets)?;
        ordinal
    };
    let mut path = format!("{STYLES}/style:style[{ordinal}]");
    if !has_group {
        let position = if group(key) == "style:chart-properties" {
            Action::Prepend
        } else {
            Action::Append
        };
        change(xml, &path, position, &["<", group(key), "/>"].concat())?;
    }
    path.push('/');
    path.push_str(group(key));
    Ok(path)
}

// A text span overrides its chart title. Runs using one text style can
// be retargeted together. Replacing the text collapses runs to the first.
fn writable_title_style(
    xml: &mut Vec<u8>,
    title: Option<&Element>,
    replacement: Option<&str>,
    key: Key,
) -> Result<String> {
    if replacement.map_or(title.is_none(), str::is_empty) {
        return Err(unsupported("set a chart title before formatting it"));
    }
    if let Some(t) = title {
        if t.children().len() > 1 {
            return Err(unsupported("a chart title must have a single paragraph"));
        }
        if let Some(p) = t.children().first() {
            let first = span(t);
            let name = first.and_then(style_ref);
            let count = if replacement.is_some() {
                1
            } else {
                p.children().len()
            };
            if !p.text().trim().is_empty() && !p.children().is_empty() {
                return Err(unsupported(
                    "the title mixes styled runs with unstyled text",
                ));
            }
            if replacement.is_none()
                && p.children().iter().any(|e| {
                    e.local_name() != "span"
                        || e.namespace_uri() != Some(ns::TEXTNS)
                        || style_ref(e) != name
                        || !e.children().is_empty()
                })
            {
                return Err(unsupported(
                    "replace the title text before formatting runs with different styles",
                ));
            }
            if name.is_some() {
                return writable_style(
                    xml,
                    chart_path!("/chart:title/text:p/text:span"),
                    first,
                    key,
                    count,
                );
            }
        }
    }
    writable_style(xml, TITLE, title, key, 1)
}

fn admit(
    axis: Option<usize>,
    props: &Props<'_>,
    values: &[Option<Value<'_>>],
) -> Result<Vec<Option<String>>> {
    let (table, fields) = keys(axis);
    let mut changes = vec![None; table.len()];
    for (name, value) in props.iter() {
        let name = name.as_str();
        let name = match name.to_ascii_lowercase().as_str() {
            "htitle" => "catTitle",
            "vtitle" => "axisTitle",
            _ => name,
        };
        let i = table
            .iter()
            .position(|p| p.name.eq_ignore_ascii_case(name))
            .ok_or_else(|| {
                Error::new(Code::UnsupportedProperty, "unknown ODF chart property")
                    .with_property_wire(name.to_owned())
            })?;
        let mut entry = Entry::read(table[i]);
        if entry.spec.access.set {
            entry.access = Access::Set(fields[i]);
        }
        if fields[i] == Log {
            entry.spec.ty = ValueType::Scalar;
        }
        entry.clear = entry.spec.admission.clear;
        if changes[i]
            .replace(entry.prepare(Operation::Set, value, encode)?)
            .is_some()
        {
            return Err(
                Error::new(Code::InvalidArgument, "duplicate chart property")
                    .with_property_wire(table[i].name),
            );
        }
    }
    // Compare the whole request against the immutable read projection.
    // Duplicate detection has already run, including for aliases.
    for (i, slot) in changes.iter_mut().enumerate() {
        if let (Some(next), Some(old)) = (slot.as_ref(), values[i].as_ref())
            && encode(fields[i], Some(old.as_scalar())).as_ref().ok() == Some(next)
        {
            *slot = None;
        }
    }
    let [min, max, major, minor, log] = [Min, Max, Major, Minor, Log].map(|key| {
        fields
            .iter()
            .position(|&k| k == key)
            .expect("both tables include axis scale properties")
    });
    let number = |i: usize| {
        changes[i]
            .as_ref()
            .and_then(|v| v.parse::<f64>().ok())
            .or_else(|| match &values[i] {
                Some(Value::Number(n)) => Some(*n),
                _ => None,
            })
    };
    if [min, max, log].iter().any(|&i| changes[i].is_some()) {
        let logarithmic = changes[log]
            .as_deref()
            .map_or(values[log].is_some(), |v| v == "true");
        let field = if changes[min].is_some() {
            min
        } else if changes[max].is_some() {
            max
        } else {
            log
        };
        if number(min).zip(number(max)).is_some_and(|(a, b)| a >= b) {
            return Err(Error::new(
                Code::InvalidValue,
                "the axis minimum must be below its maximum",
            )
            .with_property_wire(table[field].name));
        }
        if logarithmic && number(min).or(number(max)).is_some_and(|n| n <= 0.) {
            return Err(
                Error::new(Code::InvalidValue, "logarithmic bounds must be positive")
                    .with_property_wire(table[field].name),
            );
        }
    }
    // ODF stores a count of subdivisions. Preserve the reported interval
    // when just the major step changes, even if minorUnit was supplied too.
    if (changes[major].is_some() || changes[minor].is_some())
        && let Some(step) = number(minor)
    {
        let unit = number(major).ok_or_else(|| {
            unsupported("minorUnit needs an explicit majorUnit").with_property_wire("minorUnit")
        })?;
        let n = unit / step;
        if !(1.0..=f64::from(i32::MAX)).contains(&n)
            || (n.round() - n).abs() > f64::EPSILON * n * 2.0
        {
            let property = if changes[minor].is_some() {
                "minorUnit"
            } else {
                "majorUnit"
            };
            return Err(unsupported(
                "minorUnit must divide majorUnit into a whole number of intervals",
            )
            .with_property_wire(property));
        }
        changes[minor] = Some(n.round().to_string());
    }
    Ok(changes)
}

impl Model {
    pub(crate) fn edit(
        &self,
        source: &str,
        axis: Option<usize>,
        props: &Props<'_>,
        values: &[Option<Value<'_>>],
    ) -> Result<Option<String>> {
        let (table, fields) = keys(axis);
        let changes = admit(axis, props, values)?;
        let Some(first) = changes.iter().position(Option::is_some) else {
            return Ok(None);
        };
        if !Document::parse(source.as_bytes())?.canonical_prefixes(&[
            ("chart", ns::CHARTNS),
            ("office", ns::OFFICENS),
            ("style", ns::STYLENS),
            ("text", ns::TEXTNS),
            ("fo", ns::FONS),
        ]) {
            return Err(
                unsupported("the chart rebinds a required ODF namespace prefix")
                    .with_property_wire(table[first].name),
            );
        }
        let new_title = fields
            .iter()
            .position(|k| *k == Title)
            .and_then(|i| changes[i].as_deref());
        let mut draft = Draft {
            xml: source.as_bytes().to_vec(),
            title: new_title,
            title_style: None,
            value_style: None,
        };
        for (i, (&k, v)) in fields.iter().zip(&changes).enumerate() {
            if let Some(value) = v {
                self.apply(&mut draft, axis, k, value)
                    .map_err(|error| error.with_property_wire(table[i].name))?;
            }
        }
        String::from_utf8(draft.xml)
            .map(Some)
            .map_err(|_| invalid())
    }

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
                elem.and_then(|e| e.children_of_kind(Kind::Title).next()),
                v,
            )?,
            Legend => set_legend(&mut draft.xml, elem, v)?,
            Grid | MinorGrid => {
                let class = if k == Grid { "major" } else { "minor" };
                let grids = elem.ok_or_else(|| unsupported("gridlines need an axis"))?;
                let index = grids.children_of_kind(Kind::Grid).position(|g| {
                    g.attribute(Some(ns::CHARTNS), "class").unwrap_or("major") == class
                });
                match (index, v) {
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
                        && self.root.attribute(Some(ns::CHARTNS), "class") != Some("chart:bar")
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
                set_attribute(&mut draft.xml, style, k.attribute(), v, 1)?;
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

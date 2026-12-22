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

const ROOT: &str = "/office:document-content/office:body/office:chart/chart:chart";
const STYLES: &str = "/office:document-content/office:automatic-styles";
static LEGENDS: [(&str, &str); 6] = [
    ("none", ""),
    ("bottom", "bottom"),
    ("top", "top"),
    ("left", "start"),
    ("right", "end"),
    ("topRight", "top-end"),
];

fn unsupported() -> Error {
    Error::new(
        Code::UnsupportedCapability,
        "this chart or value cannot be represented by the ODF chart editor",
    )
}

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
    let lower = || t.to_ascii_lowercase();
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
            _ => return Err(unsupported()),
        },
        Legend => LEGENDS[match lower().as_str() {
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
        Orientation => match lower().as_str() {
            "minmax" | "false" => "false",
            "maxmin" | "true" => "true",
            _ => return Err(invalid()),
        }
        .into(),
        Log => match lower().as_str() {
            "false" | "no" | "none" | "linear" => "false",
            "true" | "yes" | "log" => "true",
            _ => match t.parse::<f64>() {
                Ok(10.) => "true",
                Ok(2.0..=1000.0) => return Err(unsupported()),
                _ => return Err(invalid()),
            },
        }
        .into(),
        Grid | MinorGrid => match lower().as_str() {
            "true" | "show" => "true",
            "false" | "hide" | "none" => "false",
            _ => return Err(unsupported()),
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

    fn target(&self, axis: Option<usize>, k: Key) -> Option<usize> {
        axis.or_else(|| {
            self.axes
                .iter()
                .position(|&role| role == if k == CatTitle { "category" } else { "value" })
        })
    }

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
            Bold => Value::Bool(attr(k)? == "bold"),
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

fn style(doc: &Document<'_>, el: &Element) -> Option<usize> {
    let name = el.attribute(Some(ns::CHARTNS), "style-name")?;
    let auto = doc.children(0, "office:automatic-styles").next()?;
    doc.children(auto, "style:style").find(|&id| {
        doc.attribute(id, "style:name").as_deref() == Some(name)
            && doc.attribute(id, "style:family").as_deref() == Some("chart")
    })
}

fn group(key: Key) -> &'static str {
    if matches!(key, Font | Size | Bold | Color) {
        "style:text-properties"
    } else {
        "style:chart-properties"
    }
}

fn style_value(doc: &Document<'_>, el: &Element, key: Key) -> Option<String> {
    let props = doc.children(style(doc, el)?, group(key)).next()?;
    doc.attribute(props, key.attribute())
}

fn change(xml: &mut Vec<u8>, path: &str, action: Action, fragment: &str) -> Result<()> {
    let (updated, count) = xpath::edit(xml, path, action, Some(fragment))?;
    if count != 1 || updated.len() > litchi_odf_common::package::edit::MAX_CONTENT_REPLACEMENT_BYTES
    {
        return Err(unsupported());
    }
    *xml = updated;
    Ok(())
}

fn set_legend(xml: &mut Vec<u8>, elem: Option<&Element>, v: &str) -> Result<()> {
    let path = format!("{ROOT}/chart:legend");
    if v.is_empty() {
        if elem.is_some() {
            change(xml, &path, Action::Remove, "")?
        }
    } else if elem.is_none() {
        change(
            xml,
            &format!("{ROOT}/chart:plot-area"),
            Action::InsertBefore,
            &format!(
                r#"<chart:legend chart:legend-position="{v}" style:legend-expansion="balanced"/>"#
            ),
        )?;
    } else {
        if v == "top-end"
            && elem.is_some_and(|e| e.attribute(Some(ns::CHARTNS), "legend-align").is_some())
        {
            return Err(unsupported());
        }
        change(
            xml,
            &path,
            Action::SetAttr,
            &format!("chart:legend-position={v}"),
        )?;
    }
    Ok(())
}

fn set_title(
    xml: &mut Vec<u8>,
    parent: &str,
    existing: Option<&Element>,
    text: &str,
) -> Result<()> {
    let path = format!("{parent}/chart:title");
    if text.is_empty() {
        if existing.is_some() {
            change(xml, &path, Action::Remove, "")?
        }
        return Ok(());
    }
    if existing.is_some_and(|e| e.attribute(Some(ns::TABLENS), "cell-range").is_some()) {
        return Err(unsupported());
    }
    // CDATA keeps whitespace between escaped characters through the
    // fragment splicer's indentation removal.
    let text = text.replace("]]>", "]]]]><![CDATA[>");
    let p = format!("<text:p><![CDATA[{text}]]></text:p>");
    match existing {
        None => change(
            xml,
            parent,
            Action::Prepend,
            &format!("<chart:title>{p}</chart:title>"),
        ),
        Some(t) if t.children().is_empty() => change(xml, &path, Action::Append, &p),
        Some(_) => change(xml, &format!("{path}/text:p"), Action::Replace, &p),
    }
}

// Clone the complete automatic style once per edited element. Producer
// attributes, data styles and other property groups travel with the copy.
fn derive(xml: &mut Vec<u8>, owner: &str, source: Option<&Element>, key: Key) -> Result<String> {
    let doc = Document::parse(xml)?;
    let auto = doc.children(0, "office:automatic-styles").next();
    let old = source.and_then(|e| style(&doc, e));
    if old.is_none()
        && source.is_some_and(|e| e.attribute(Some(ns::CHARTNS), "style-name").is_some())
    {
        return Err(unsupported());
    }
    let has_group = old.is_some_and(|i| doc.children(i, group(key)).next().is_some());
    let copy = if let Some(i) = old {
        std::str::from_utf8(doc.fragment(i))
            .map_err(|_| unsupported())?
            .to_owned()
    } else {
        r#"<style:style style:family="chart"/>"#.to_owned()
    };
    if copy.contains("xml:id") {
        return Err(unsupported());
    }
    let mut number = xml.len();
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
    let path = format!("{STYLES}/style:style[last()]");
    change(xml, &path, Action::SetAttr, &format!("style:name={name}"))?;
    change(
        xml,
        owner,
        Action::SetAttr,
        &format!("chart:style-name={name}"),
    )?;
    if !has_group {
        let position = if group(key) == "style:chart-properties" {
            Action::Prepend
        } else {
            Action::Append
        };
        change(xml, &path, position, &format!("<{}/>", group(key)))?;
    }
    Ok(format!(
        "{STYLES}/style:style[@style:name='{name}']/{}",
        group(key)
    ))
}

fn admit(axis: Option<usize>, props: &Props<'_>) -> Result<Vec<Option<String>>> {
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
    Ok(changes)
}

impl Model {
    pub(crate) fn edit(
        &self,
        source: &str,
        axis: Option<usize>,
        props: &Props<'_>,
    ) -> Result<String> {
        let doc = Document::parse(source.as_bytes())?;
        if !doc.canonical_prefixes(&[
            ("chart", ns::CHARTNS),
            ("office", ns::OFFICENS),
            ("style", ns::STYLENS),
            ("text", ns::TEXTNS),
            ("fo", ns::FONS),
        ]) {
            return Err(unsupported());
        }
        let (_, fields) = keys(axis);
        let changes = admit(axis, props)?;
        let get = |key| {
            fields
                .iter()
                .position(|k| *k == key)
                .and_then(|i| changes[i].as_deref())
        };
        let current = |k| self.element(axis, k).and_then(|e| style_value(&doc, e, k));
        let number = |k| {
            get(k)
                .map(str::to_owned)
                .or_else(|| current(k))
                .and_then(|n| n.parse::<f64>().ok())
        };
        if get(Min).is_some() || get(Max).is_some() || get(Log).is_some() {
            let log = get(Log)
                .map(str::to_owned)
                .or_else(|| current(Log))
                .as_deref()
                == Some("true");
            if number(Min).zip(number(Max)).is_some_and(|(a, b)| a >= b)
                || log && number(Min).or(number(Max)).is_some_and(|n| n <= 0.)
            {
                return Err(invalid());
            }
        }
        let mut xml = source.as_bytes().to_vec();
        let mut title_style = None;
        let mut value_style = None;
        for (&k, v) in fields.iter().zip(&changes) {
            let Some(v) = v else { continue };
            let elem = self.element(axis, k);
            let title = matches!(k, Font | Size | Bold | Color);
            let target = self.target(axis, k);
            let axis_path = |i: usize| format!("{ROOT}/chart:plot-area/chart:axis[{}]", i + 1);
            let path = || target.map(axis_path).ok_or_else(unsupported);
            match k {
                Title => set_title(&mut xml, ROOT, elem, v)?,
                CatTitle | AxisTitle => set_title(
                    &mut xml,
                    &path()?,
                    elem.and_then(|e| e.children_of_kind(Kind::Title).next()),
                    v,
                )?,
                Legend => set_legend(&mut xml, elem, v)?,
                Grid | MinorGrid => {
                    let class = if k == Grid { "major" } else { "minor" };
                    let grids = elem.ok_or_else(unsupported)?;
                    let index = grids.children_of_kind(Kind::Grid).position(|g| {
                        g.attribute(Some(ns::CHARTNS), "class").unwrap_or("major") == class
                    });
                    match (index, v.as_str()) {
                        (Some(i), "false") => {
                            // Removing the major grid may have moved the minor grid.
                            let selector = if k == MinorGrid {
                                "@chart:class='minor'".to_owned()
                            } else {
                                (i + 1).to_string()
                            };
                            change(
                                &mut xml,
                                &format!("{}/chart:grid[{selector}]", path()?),
                                Action::Remove,
                                "",
                            )?;
                        },
                        (None, "true") => change(
                            &mut xml,
                            &path()?,
                            Action::Append,
                            &format!(r#"<chart:grid chart:class="{class}"/>"#),
                        )?,
                        _ => {},
                    }
                },
                _ => {
                    let (slot, owner) = if title {
                        if get(Title).map_or(elem.is_none(), str::is_empty) {
                            return Err(unsupported());
                        }
                        (&mut title_style, format!("{ROOT}/chart:title"))
                    } else {
                        if matches!(k, Gap | Overlap)
                            && self.root.attribute(Some(ns::CHARTNS), "class") != Some("chart:bar")
                        {
                            return Err(unsupported());
                        }
                        if !matches!(k, Visible | Orientation)
                            && self.axes.get(target.ok_or_else(unsupported)?) == Some(&"category")
                        {
                            return Err(unsupported());
                        }
                        (&mut value_style, path()?)
                    };
                    let data = if k == Minor {
                        let n = number(Major).ok_or_else(unsupported)?
                            / number(Minor).ok_or_else(invalid)?;
                        if !(1.0..=f64::from(i32::MAX)).contains(&n) || (n.round() - n).abs() > 1e-9
                        {
                            return Err(unsupported());
                        }
                        n.round().to_string()
                    } else {
                        v.clone()
                    };
                    let assignment = format!("{}={data}", k.attribute());
                    if slot.is_none() {
                        *slot = Some(derive(&mut xml, &owner, elem, k)?);
                    }
                    change(
                        &mut xml,
                        slot.as_deref().ok_or_else(unsupported)?,
                        Action::SetAttr,
                        &assignment,
                    )?;
                    if k == Visible && axis.is_none() {
                        let i = self.target(None, CatTitle).ok_or_else(unsupported)?;
                        let other =
                            derive(&mut xml, &axis_path(i), self.element(None, CatTitle), k)?;
                        change(&mut xml, &other, Action::SetAttr, &assignment)?;
                    }
                },
            }
        }
        String::from_utf8(xml).map_err(|_| unsupported())
    }
}

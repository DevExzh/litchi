//! The ODP parts: shape and text hyperlinks, line breaks, table columns,
//! media typing, equations (formula objects) and chart series and axes.
//!
//! Hyperlinks, line breaks, columns and media read the bytes of their
//! indexed node through `litchi_odp::scene::parts` on demand. Equations
//! and charts live in package subdocuments; they are read once per
//! handle, on the first read that needs them, into [`Index`].

use litchi_odf_common::chart::{Dimension, Element, Kind as ChartKind};
use litchi_odp::scene::{FrameContent, Object, ObjectRef, Scene, Scope, ShapeAction};

use super::Odp;
use crate::Result;

/// The equations and charts of one handle.
pub(crate) struct Index {
    equations: Vec<(ObjectRef, Equation)>,
    charts: Vec<(ObjectRef, Chart)>,
}

/// One equation (a formula object).
pub(crate) struct Equation {
    /// The StarMath annotation, or the MathML token text.
    pub(crate) text: String,
    /// The MathML converted to LaTeX.
    pub(crate) latex: Option<String>,
}

/// The series and axes of one chart object.
#[derive(Default)]
pub(crate) struct Chart {
    pub(super) chart_type: Option<String>,
    pub(crate) series: Vec<Series>,
    pub(crate) axes: Vec<Axis>,
}

/// One `chart:series`.
pub(crate) struct Series {
    pub(crate) values: Option<String>,
    pub(crate) label: Option<String>,
    pub(crate) class: Option<String>,
    pub(crate) axis: Option<String>,
    pub(crate) points: usize,
}

/// One `chart:axis`.
pub(crate) struct Axis {
    pub(crate) dimension: Option<&'static str>,
    pub(crate) name: Option<String>,
    pub(crate) title: Option<String>,
    pub(crate) categories: Option<String>,
    pub(crate) style: Option<String>,
}

impl Axis {
    /// The DOCX/PPTX role of the axis: `category` (x), `value` (y) or
    /// `series` (z).
    pub(crate) fn role(&self) -> Option<&'static str> {
        match self.dimension {
            Some("x") => Some("category"),
            Some("y") => Some("value"),
            Some("z") => Some("series"),
            _ => None,
        }
    }
}

/// The content part of the package subdocument `href` names (`./Object 1`
/// → `Object 1/content.xml`), or `None` for a link outside the package.
fn subdocument(href: &str) -> Option<String> {
    let path = href
        .strip_prefix("./")
        .unwrap_or(href)
        .trim_end_matches('/');
    if path.is_empty() || path.contains(':') || path.starts_with('/') || path.starts_with("..") {
        return None;
    }
    Some(format!("{path}/content.xml"))
}

/// Every embedded-object frame of the slides, groups included, in document
/// order with its reference.
fn object_frames(scene: &Scene) -> Vec<(ObjectRef, &Object)> {
    fn walk<'s>(
        page: usize,
        path: &mut Vec<usize>,
        objects: &'s [Object],
        out: &mut Vec<(ObjectRef, &'s Object)>,
    ) {
        for (index, object) in objects.iter().enumerate() {
            path.push(index);
            if object.content() == FrameContent::Object {
                out.push((
                    ObjectRef {
                        page,
                        scope: Scope::Page,
                        path: path.clone(),
                    },
                    object,
                ));
            }
            walk(page, path, object.children(), out);
            path.pop();
        }
    }
    let mut out = Vec::new();
    for (page, slide) in scene.pages().iter().enumerate() {
        walk(page, &mut Vec::new(), slide.objects(), &mut out);
    }
    out
}

impl Index {
    /// Read the equations and charts of `file`.
    pub(super) fn build(file: &Odp) -> Result<Self> {
        let scene = file.scene()?;
        let xml = file.content_xml()?;
        let mut equations = Vec::new();
        let mut charts = Vec::new();
        for (reference, object) in object_frames(scene) {
            let content = |href: Option<&str>| -> Result<Option<String>> {
                let Some(path) = href.and_then(subdocument) else {
                    return Ok(None);
                };
                Ok(file
                    .member(&path)?
                    .and_then(|bytes| String::from_utf8(bytes).ok()))
            };
            if object.class() == Some("chart") {
                // A frame's last link can belong to its preview image.
                let href = super::picture::object_reference(xml, object)
                    .and_then(|href| litchi_odf_common::package::resolve_package_path(&href).ok());
                let chart = match content(href.as_deref())? {
                    Some(xml) => match litchi_odf_common::chart::reader::read_with_orientation(
                        &xml,
                        file.odf_options().xml_limits_value(),
                    ) {
                        Ok((element, swapped)) => summarize(&element, swapped),
                        Err(_) => Chart::default(),
                    },
                    None => Chart::default(),
                };
                charts.push((reference, chart));
                continue;
            }
            let subdocument_xml;
            let mathml = match litchi_odp::scene::parts::inline_math(xml, object) {
                Some(math) => Some(math),
                None => {
                    subdocument_xml = content(object.href())?;
                    subdocument_xml.as_deref()
                },
            };
            if let Some(mathml) = mathml
                && let Some(text) = litchi_odp::scene::parts::formula_text(mathml)
            {
                let latex = crate::format::odf_math::latex(mathml);
                equations.push((reference, Equation { text, latex }));
            }
        }
        Ok(Self { equations, charts })
    }

    /// The equation of an object, when the object is a formula object.
    pub(crate) fn equation(&self, object: &ObjectRef) -> Option<&Equation> {
        self.equations
            .iter()
            .find(|(held, _)| held == object)
            .map(|(_, equation)| equation)
    }

    /// The series and axes of a chart object.
    pub(crate) fn chart(&self, object: &ObjectRef) -> Option<&Chart> {
        // Frames were visited in page and child-path order.
        let i = self
            .charts
            .binary_search_by(|(held, _)| {
                held.page
                    .cmp(&object.page)
                    .then_with(|| held.path.cmp(&object.path))
            })
            .ok()?;
        let (held, chart) = &self.charts[i];
        (held == object).then_some(chart)
    }
}

/// Use the same chart names as Writer. A chart:bar plot can have either orientation.
fn chart_type(element: &Element, swapped: Option<bool>) -> Option<String> {
    use litchi_odf_common::chart::ChartClassKind;
    let class = element.chart_class().ok()?;
    let name = match class.kind() {
        ChartClassKind::Bar if swapped? => "bar",
        ChartClassKind::Bar => "column",
        ChartClassKind::Circle => "pie",
        ChartClassKind::Ring => "doughnut",
        ChartClassKind::Extension | ChartClassKind::Unknown => return None,
        _ => class.lexical().rsplit(':').next()?,
    };
    Some(name.to_owned())
}

/// The series and axes of a chart's plot area.
fn summarize(element: &Element, swapped: Option<bool>) -> Chart {
    let chart_type = chart_type(element, swapped);
    let Some(plot) = element.plot_area() else {
        return Chart {
            chart_type,
            ..Chart::default()
        };
    };
    let series = plot
        .series()
        .map(|series| Series {
            values: series.values_range().map(str::to_owned),
            label: series.label_cell().map(str::to_owned),
            class: series.class_name().map(str::to_owned),
            axis: series.attached_axis().map(str::to_owned),
            points: series
                .data_points()
                .map(|point| point.repeated().unwrap_or(1) as usize)
                .sum(),
        })
        .collect();
    let axes = plot
        .axes()
        .map(|axis| Axis {
            dimension: match axis.dimension() {
                Ok(Dimension::X) => Some("x"),
                Ok(Dimension::Y) => Some("y"),
                Ok(Dimension::Z) => Some("z"),
                _ => None,
            },
            name: axis.name().map(str::to_owned),
            title: axis
                .element()
                .children_of_kind(ChartKind::Title)
                .next()
                .map(Element::all_text),
            categories: axis.categories_range().map(str::to_owned),
            style: axis.style_name().map(str::to_owned),
        })
        .collect();
    Chart {
        chart_type,
        series,
        axes,
    }
}

/// Resolve a slide jump or check a proposed rename against the same snapshot.
pub(super) fn page_named(file: &Odp, name: &str) -> Option<usize> {
    let scene = file.scene().ok()?;
    file.0
        .page_names
        .get_or_init(|| {
            let mut pages = std::collections::HashMap::new();
            for (index, page) in scene.pages().iter().enumerate() {
                if let Some(name) = page.name() {
                    pages.entry(name.to_owned()).or_insert(index);
                }
            }
            pages
        })
        .get(name)
        .copied()
}

// Preferred spellings precede aliases for the same jump.
static ACTIONS: &[(&str, &str, Option<ShapeAction>)] = &[
    ("firstslide", "first-page", Some(ShapeAction::FirstPage)),
    ("lastslide", "last-page", Some(ShapeAction::LastPage)),
    ("nextslide", "next-page", Some(ShapeAction::NextPage)),
    (
        "previousslide",
        "previous-page",
        Some(ShapeAction::PreviousPage),
    ),
    (
        "prevslide",
        "previous-page",
        Some(ShapeAction::PreviousPage),
    ),
    ("endshow", "stop", Some(ShapeAction::Stop)),
    ("none", "", None),
    ("hide", "", None),
    ("execute", "", None),
    ("verb", "", None),
    ("fade-out", "", None),
    ("sound", "", None),
    ("last-visited-page", "", None),
];

#[inline(never)]
fn action(link: &str) -> Option<&'static Option<ShapeAction>> {
    ACTIONS
        .iter()
        .find(|entry| entry.0.eq_ignore_ascii_case(link))
        .map(|entry| &entry.2)
}

/// The DOCX/PPTX `link` value of a shape's click action: a URL,
/// `slide[N]` for a page jump, or the PresentationML jump names.
pub(crate) fn click_link(file: &Odp, click: &litchi_odp::scene::parts::Click) -> Option<String> {
    match click.action() {
        None | Some("show") => {
            let href = click.href()?;
            if let Some(name) = href.strip_prefix('#') {
                return Some(match page_named(file, name) {
                    Some(page) => format!("slide[{}]", page + 1),
                    None => href.to_owned(),
                });
            }
            // A file named after a native action or a jump needs the
            // explicit relative spelling to round-trip through `link`.
            if action(href).is_some()
                || href
                    .get(..6)
                    .is_some_and(|s| s.eq_ignore_ascii_case("slide["))
                    && href.ends_with(']')
            {
                return Some(format!("./{href}"));
            }
            Some(href.to_owned())
        },
        Some("none") => None,
        Some(other) => Some(
            ACTIONS
                .iter()
                .find(|entry| entry.2.is_some() && entry.1 == other)
                .map_or(other, |entry| entry.0)
                .to_owned(),
        ),
    }
}

/// A unified `link` value as an ODP click action.
pub(crate) fn shape_action(scene: &Scene, link: &str) -> Result<ShapeAction> {
    use crate::{Code, Error};
    if let Some(Some(jump)) = action(link) {
        return Ok(jump.clone());
    }
    let lower = link.to_ascii_lowercase();
    Ok(
        if let Some(number) = lower
            .strip_prefix("slide[")
            .and_then(|rest| rest.strip_suffix(']'))
        {
            let index = number
                .parse::<usize>()
                .ok()
                .and_then(|number| number.checked_sub(1))
                .ok_or_else(|| {
                    Error::new(
                        Code::InvalidValue,
                        "a slide link names a slide by its 1-based number",
                    )
                })?;
            let page = scene.pages().get(index).ok_or_else(|| {
                Error::new(
                    Code::UnsupportedProperty,
                    "the slide link names a slide past the end",
                )
            })?;
            let name = page.name().ok_or_else(|| {
                Error::new(
                    Code::UnsupportedProperty,
                    "the target slide has no draw:name to link to",
                )
            })?;
            ShapeAction::Page(name.to_owned())
        } else {
            check_url(link).map_err(|e| Error::new(Code::InvalidValue, e))?;
            ShapeAction::Url(link.to_owned())
        },
    )
}

/// Refuse script, data, file and archive links (OfficeCLI's allow-list).
pub(crate) fn check_url(link: &str) -> std::result::Result<(), &'static str> {
    let lower = link.trim().to_ascii_lowercase();
    if ["javascript:", "vbscript:", "data:", "file:", "jar:"]
        .iter()
        .any(|scheme| lower.starts_with(scheme))
    {
        return Err("script, data, file and archive links are refused");
    }
    if link.trim().is_empty() {
        return Err("a hyperlink needs a non-empty target");
    }
    Ok(())
}

/// The semantic kind an object takes among slide objects: `Video` or
/// `Audio` for a plugin frame of that media, `Equation` for a formula
/// object; `None` for every other object.
pub(crate) fn semantic_kind(
    file: &Odp,
    reference: &ObjectRef,
    object: &Object,
) -> Result<Option<super::spec::Kind>> {
    use super::spec::Kind;
    Ok(match object.content() {
        FrameContent::Plugin => {
            let xml = file.content_xml()?;
            match litchi_odp::scene::parts::plugin(xml, object)
                .and_then(|plugin| plugin.media_kind())
            {
                Some(litchi_odp::scene::parts::MediaKind::Video) => Some(Kind::Video),
                Some(litchi_odp::scene::parts::MediaKind::Audio) => Some(Kind::Audio),
                _ => None,
            }
        },
        FrameContent::Object if object.class() != Some("chart") => {
            file.parts()?.equation(reference).map(|_| Kind::Equation)
        },
        _ => None,
    })
}

/// Whether a shape has a hyperlink: a click action or a link run.
pub(crate) fn shape_has_link(file: &Odp, scene: &Scene, object: &ObjectRef) -> Result<bool> {
    let Some(shape) = scene.object(object) else {
        return Ok(false);
    };
    let xml = file.content_xml()?;
    Ok(litchi_odp::scene::parts::shape_click(xml, shape).is_some()
        || shape
            .story()
            .and_then(super::node::first_link_run)
            .is_some())
}

/// The number of line breaks of a paragraph.
pub(crate) fn line_break_count(
    file: &Odp,
    scene: &Scene,
    story: &litchi_odp::scene::StoryRef,
    paragraph: usize,
) -> Result<usize> {
    let xml = file.content_xml()?;
    Ok(scene
        .story(story)
        .and_then(|story| story.paragraphs().get(paragraph))
        .map_or(0, |paragraph| {
            litchi_odp::scene::parts::line_breaks(xml, paragraph).len()
        }))
}

/// The number of declared columns of a table frame.
pub(crate) fn column_count(file: &Odp, scene: &Scene, object: &ObjectRef) -> Result<usize> {
    let xml = file.content_xml()?;
    Ok(scene
        .object(object)
        .and_then(Object::table)
        .map_or(0, |table| {
            litchi_odp::scene::parts::table_columns(xml, table)
                .iter()
                .map(|column| column.repeat() as usize)
                .sum()
        }))
}

//! The ODT parts: master-page headers and footers, list styles as numbering
//! definitions, instances and levels, body text fields, tables of contents,
//! tab stops, drawing shapes, equations (formula objects) and table columns.
//!
//! Every part reads through the leaf part index
//! ([`litchi_odt::body::Parts`]), built once per handle on the first part
//! read, so the paths, queries and views of the structural kinds never pay
//! for it. Parts are reached by path and by queries that name them; the
//! views of the root, the body, paragraphs and tables list the structural
//! kinds only (DOC's views do the same).

use std::borrow::Cow;
use std::ops::Range;

use litchi_odt::body::parts::{ListLevel, ListLevelKind, RegionKind, Shape, TabStop};
use litchi_odt::body::{Body, Kind as LeafKind, NodeId, Parts, PartsView, TextField};

use super::node::{Node, Part, Step, Target};
use super::spec::Kind;
use super::{Odt, core_error};
use crate::error::Result;
use crate::node::Value;
use crate::path::navigate::KindSet;
use crate::value::{Length, LengthContext};

/// The part index of one handle: the leaf index, the body's text fields
/// (by their byte ranges) and its equations.
pub(crate) struct Index {
    parts: Parts,
    rubies: std::sync::OnceLock<Box<litchi_odt::body::Rubies>>,
    fields: Vec<Range<usize>>,
    equations: Vec<Equation>,
    pub(super) objects: super::objects::Objects,
}

/// One equation (a formula object): its index among the leaf objects, its
/// text (the StarMath annotation, or the MathML token text) and its LaTeX.
struct Equation {
    object: usize,
    text: String,
    latex: Option<String>,
}

impl Index {
    /// Index the parts of `odt`'s body; formula objects stored as package
    /// subdocuments are read here, once.
    pub(super) fn build(odt: &Odt) -> Result<Self> {
        let body = odt.body()?;
        let mut parts = Parts::build(body).map_err(core_error)?;
        if odt.is_flat() {
            parts.shared_automatic_styles();
        }
        let fields = litchi_odt::body::fields(body)
            .map_err(core_error)?
            .iter()
            .map(TextField::range)
            .collect();
        let mut equations = Vec::new();
        let mut objects = super::objects::Objects::default();
        let mut known = std::collections::HashMap::new();
        for (object, embedded) in parts.view(body).objects().enumerate() {
            if embedded.inline_math().is_none()
                && let Some(href) = embedded.href()
                && objects.record(odt, &mut known, object, &href)?
            {
                continue;
            }
            let subdocument_xml;
            let mathml = match embedded.inline_math() {
                Some(math) => Some(math),
                None => {
                    subdocument_xml = match embedded.href().as_deref().and_then(subdocument) {
                        Some(path) => odt
                            .member(&path)?
                            .and_then(|bytes| String::from_utf8(bytes).ok()),
                        None => None,
                    };
                    subdocument_xml.as_deref()
                },
            };
            if let Some(mathml) = mathml
                && let Some(text) = litchi_odt::body::parts::formula_text(mathml)
            {
                equations.push(Equation {
                    object,
                    text,
                    latex: crate::format::odf_math::latex(mathml),
                });
            }
        }
        Ok(Self {
            parts,
            rubies: Default::default(),
            fields,
            equations,
            objects,
        })
    }

    pub(super) fn view<'a>(&'a self, body: Body<'a>) -> PartsView<'a> {
        self.parts.view(body)
    }
}

/// The content part of the package subdocument an object's `xlink:href`
/// names (`./Object 1` → `Object 1/content.xml`), or `None` for a link
/// outside the package.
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

/// The body and part view of a handle.
fn view(odt: &Odt) -> Result<(Body<'_>, PartsView<'_>, &Index)> {
    let body = odt.body()?;
    let index = odt.parts()?;
    Ok((body, index.view(body), index))
}

fn count(value: usize) -> u32 {
    u32::try_from(value).unwrap_or(u32::MAX)
}

/// The header (or footer) regions, as indexes among every region.
pub(super) fn regions(odt: &Odt, header: bool) -> Result<Vec<u32>> {
    let (_, view, _) = view(odt)?;
    Ok(view
        .regions()
        .filter(|region| region.kind().is_header() == header)
        .map(|region| count(region.index()))
        .collect())
}

/// The DOCX `type` of a region: `default`, `even` or `first`.
pub(super) const fn region_type(kind: RegionKind) -> &'static str {
    match kind {
        RegionKind::HeaderLeft | RegionKind::FooterLeft => "even",
        RegionKind::HeaderFirst | RegionKind::FooterFirst => "first",
        _ => "default",
    }
}

/// The type of region `index`.
pub(super) fn region_type_of(odt: &Odt, index: u32) -> Result<Option<&'static str>> {
    let (_, view, _) = view(odt)?;
    Ok(view
        .regions()
        .nth(index as usize)
        .map(|region| region_type(region.kind())))
}

/// Paragraph bindings exclude the separate master-page namespace.
pub(super) fn body_list_count(odt: &Odt) -> Result<usize> {
    Ok(view(odt)?.1.list_styles().len())
}

/// The number of list styles.
pub(super) fn list_count(odt: &Odt) -> Result<usize> {
    let (_, view, _) = view(odt)?;
    Ok(view.definitions().len())
}

pub(super) fn list_level(odt: &Odt, list: u32, at: u32) -> Result<ListLevel<'_>> {
    let (_, view, _) = view(odt)?;
    view.definitions()
        .nth(list as usize)
        .and_then(|s| s.levels().nth(at as usize))
        .ok_or_else(|| {
            super::write::refusal(crate::Code::PathNotFound, "the numbering level is gone")
        })
}

/// The number of levels list style `list` declares.
pub(super) fn level_count(odt: &Odt, list: u32) -> Result<usize> {
    let (_, view, _) = view(odt)?;
    Ok(view
        .definitions()
        .nth(list as usize)
        .map_or(0, |style| style.levels().len()))
}

/// The level of list style `list` whose `text:level` is `ilvl + 1`.
pub(super) fn level_by_ilvl(odt: &Odt, list: u32, ilvl: u16) -> Result<Option<usize>> {
    let (_, view, _) = view(odt)?;
    Ok(view.definitions().nth(list as usize).and_then(|style| {
        style
            .levels()
            .position(|level| level.level() == ilvl.saturating_add(1))
    }))
}

pub(super) fn rubies(odt: &Odt) -> Result<&litchi_odt::body::Rubies> {
    let cache = &odt.parts()?.rubies;
    if let Some(index) = cache.get() {
        return Ok(index);
    }
    let index = litchi_odt::body::Rubies::build(odt.body()?).map_err(core_error)?;
    Ok(cache.get_or_init(|| Box::new(index)))
}

/// The number of body text fields.
pub(super) fn field_count(odt: &Odt) -> Result<usize> {
    Ok(odt.parts()?.fields.len())
}

/// The number of tables of contents.
pub(super) fn toc_count(odt: &Odt) -> Result<usize> {
    let (_, view, _) = view(odt)?;
    Ok(view.tables_of_contents().len())
}

/// The number of shapes.
pub(super) fn shape_count(odt: &Odt) -> Result<usize> {
    let (_, view, _) = view(odt)?;
    Ok(view.shapes().len())
}

/// The number of equations.
pub(super) fn equation_count(odt: &Odt) -> Result<usize> {
    Ok(odt.parts()?.equations.len())
}

/// The number of tab stops of a paragraph or heading.
pub(super) fn tab_count(odt: &Odt, paragraph: NodeId) -> Result<usize> {
    let body = odt.body()?;
    Ok(body
        .node(paragraph)
        .map_or(0, |node| litchi_odt::body::parts::tab_stops(node).len()))
}

/// Comma-separated twips for the table's declared columns.
pub(super) fn column_widths(
    odt: &Odt,
    table: litchi_odt::body::Node<'_>,
) -> Option<Value<'static>> {
    use std::fmt::Write as _;
    let (_, view, _) = view(odt).ok()?;
    let mut widths = String::new();
    for (i, column) in view.columns(table).enumerate() {
        if i >= 16_384 {
            return None;
        }
        if i != 0 {
            widths.push(',');
        }
        let width = Length::parse(&column.width()?).ok()?;
        write!(widths, "{}", width.emu().checked_add(317)? / 635).ok()?;
    }
    (!widths.is_empty()).then(|| Value::Text(widths.into()))
}

/// The number of declared columns of a table.
pub(super) fn column_count(odt: &Odt, table: NodeId) -> Result<usize> {
    let (body, view, _) = view(odt)?;
    Ok(body
        .node(table)
        .map_or(0, |node| view.columns(node).count()))
}

/// A part node under `parent`, `ordinal`th of its kind there.
pub(super) fn node<'f>(parent: &Node<'f>, kind: Kind, part: Part, ordinal: usize) -> Node<'f> {
    Node::new(
        parent.odt,
        kind,
        Target::Part(part),
        parent.address().with(Step::new(kind, count(ordinal))),
    )
}

/// The parts listed under `parent` whose kinds are in `kinds`, in the
/// order paths number them.
pub(super) fn children<'f>(parent: &Node<'f>, kinds: KindSet<Kind>) -> Result<Vec<Node<'f>>> {
    let odt = parent.odt;
    let mut out = Vec::new();
    let wants = |kind: Kind| kinds.contains(kind);
    let control = match parent.kind {
        Kind::Document => Some(Kind::FormField),
        Kind::Paragraph | Kind::Heading => Some(Kind::Sdt),
        _ => None,
    };
    if let Some(kind) = control.filter(|k| wants(*k)) {
        let range = odt
            .body()?
            .control_range(parent.id().unwrap_or(NodeId::BODY))
            .map_err(core_error)?;
        for (ordinal, i) in range.enumerate() {
            out.push(node(parent, kind, Part::Control(count(i)), ordinal));
        }
    }
    match (parent.kind, parent.target) {
        (Kind::Document, _) => {
            for (kind, header) in [(Kind::Header, true), (Kind::Footer, false)] {
                if wants(kind) {
                    for (ordinal, region) in regions(odt, header)?.into_iter().enumerate() {
                        out.push(node(parent, kind, Part::Region(region), ordinal));
                    }
                }
            }
            if wants(Kind::Numbering) && list_count(odt)? > 0 {
                out.push(node(parent, Kind::Numbering, Part::Numbering, 0));
            }
            if wants(Kind::Field) {
                for ordinal in 0..field_count(odt)? {
                    out.push(node(
                        parent,
                        Kind::Field,
                        Part::Field(count(ordinal)),
                        ordinal,
                    ));
                }
            }
            if wants(Kind::Toc) {
                for ordinal in 0..toc_count(odt)? {
                    out.push(node(parent, Kind::Toc, Part::Toc(count(ordinal)), ordinal));
                }
            }
            if wants(Kind::Revision) {
                for (i, change) in odt.revisions()?.iter().enumerate() {
                    out.push(Node::revision(odt, i, change));
                }
            }
            if wants(Kind::Ruby) {
                for ordinal in 0..rubies(odt)?.annotations().len() {
                    out.push(node(
                        parent,
                        Kind::Ruby,
                        Part::Ruby(count(ordinal)),
                        ordinal,
                    ));
                }
            }
        },
        (Kind::Body, _) => {
            if wants(Kind::Shape) {
                for ordinal in 0..shape_count(odt)? {
                    out.push(node(
                        parent,
                        Kind::Shape,
                        Part::Shape(count(ordinal)),
                        ordinal,
                    ));
                }
            }
            for kind in [Kind::Chart, Kind::Ole] {
                if wants(kind) {
                    for ordinal in 0..odt.parts()?.objects.count(kind) {
                        out.push(node(parent, kind, Part::Object(count(ordinal)), ordinal));
                    }
                }
            }
            if wants(Kind::Equation) {
                for ordinal in 0..equation_count(odt)? {
                    out.push(node(
                        parent,
                        Kind::Equation,
                        Part::Equation(count(ordinal)),
                        ordinal,
                    ));
                }
            }
        },
        (Kind::Paragraph | Kind::Heading, Target::Body(body, id)) => {
            if wants(Kind::Break)
                && let Some(p) = body.node(id)
            {
                for (i, part) in super::write::breaks::positions(p, false)
                    .into_iter()
                    .flatten()
                    .enumerate()
                {
                    out.push(node(parent, Kind::Break, part, i));
                }
            }
            if wants(Kind::Tab) {
                for ordinal in 0..tab_count(odt, id)? {
                    out.push(node(
                        parent,
                        Kind::Tab,
                        Part::Tab(id, count(ordinal)),
                        ordinal,
                    ));
                }
            }
        },
        (Kind::Table, Target::Body(_, id)) if wants(Kind::Column) => {
            for ordinal in 0..column_count(odt, id)? {
                out.push(node(
                    parent,
                    Kind::Column,
                    Part::Column(id, count(ordinal)),
                    ordinal,
                ));
            }
        },
        (Kind::Numbering, _) => {
            let lists = list_count(odt)?;
            for kind in [Kind::AbstractNum, Kind::Num] {
                if wants(kind) {
                    for ordinal in 0..lists {
                        out.push(node(parent, kind, Part::List(count(ordinal)), ordinal));
                    }
                }
            }
        },
        (Kind::AbstractNum, Target::Part(Part::List(list))) if wants(Kind::Level) => {
            for ordinal in 0..level_count(odt, list)? {
                out.push(node(
                    parent,
                    Kind::Level,
                    Part::Level(list, count(ordinal)),
                    ordinal,
                ));
            }
        },
        _ => {},
    }
    Ok(out)
}

/// Whether a node of `kind` lists parts of a kind in `kinds`.
pub(super) fn has_part_children(kind: Kind, kinds: KindSet<Kind>) -> bool {
    match kind {
        Kind::Document => [
            Kind::Header,
            Kind::Footer,
            Kind::Numbering,
            Kind::Field,
            Kind::Toc,
            Kind::Ruby,
            Kind::FormField,
            Kind::Revision,
        ]
        .iter()
        .any(|kind| kinds.contains(*kind)),
        Kind::Body => {
            kinds.contains(Kind::Shape)
                || kinds.contains(Kind::Equation)
                || kinds.contains(Kind::Chart)
                || kinds.contains(Kind::Ole)
        },
        Kind::Paragraph | Kind::Heading => {
            kinds.contains(Kind::Tab) || kinds.contains(Kind::Break) || kinds.contains(Kind::Sdt)
        },
        Kind::Table => kinds.contains(Kind::Column),
        Kind::Numbering => kinds.contains(Kind::AbstractNum) || kinds.contains(Kind::Num),
        Kind::AbstractNum => kinds.contains(Kind::Level),
        _ => false,
    }
}

/// The text of a part node: a region's, a field's displayed text, a table
/// of contents' index body, a shape's or an equation's text.
pub(super) fn text<'f>(odt: &'f Odt, part: Part) -> Result<Option<Cow<'f, str>>> {
    if let Part::Control(i) = part {
        return Ok(odt
            .body()?
            .controls()
            .map_err(core_error)?
            .get(i as usize)
            .map(|c| Cow::Borrowed(c.text.as_str())));
    }
    let (body, view, index) = view(odt)?;
    Ok(match part {
        Part::Break(..) | Part::Object(_) | Part::Control(_) => None,
        Part::Region(region) => match view.regions().nth(region as usize) {
            Some(region) => Some(Cow::Owned(region.text().map_err(core_error)?)),
            None => None,
        },
        Part::Ruby(i) => rubies(odt)?
            .annotations()
            .get(i as usize)
            .map(|r| Cow::Borrowed(r.text())),
        Part::Field(field) => index
            .fields
            .get(field as usize)
            .and_then(|range| TextField::at(body, range.clone()))
            .map(|field| Cow::Owned(field.text())),
        Part::Toc(toc) => match view.tables_of_contents().nth(toc as usize) {
            Some(toc) => Some(Cow::Owned(toc.text().map_err(core_error)?)),
            None => None,
        },
        Part::Shape(shape) => match view.shapes().nth(shape as usize) {
            Some(shape) => Some(Cow::Owned(shape.text().map_err(core_error)?)),
            None => None,
        },
        Part::Equation(equation) => index
            .equations
            .get(equation as usize)
            .map(|equation| Cow::Borrowed(equation.text.as_str())),
        Part::Numbering | Part::List(_) | Part::Level(..) | Part::Tab(..) | Part::Column(..) => {
            None
        },
    })
}

fn text_value<'a>(value: Option<Cow<'a, str>>) -> Option<Value<'a>> {
    value.map(Value::Text)
}

fn int(value: usize) -> Value<'static> {
    Value::Int(i64::try_from(value).unwrap_or(i64::MAX))
}

/// An ODF length as a unified length.
pub(super) fn length(raw: Option<&str>) -> Option<Value<'static>> {
    Length::parse(raw?).ok().map(Value::Length)
}

/// An ODF length in integer twips (the DOCX level and tab-stop unit).
pub(super) fn twips(raw: &str) -> Option<i64> {
    let emu = Length::parse(raw).ok()?.emu();
    Some((emu + emu.signum() * 317) / 635)
}

fn color(raw: Option<&str>) -> Option<Value<'static>> {
    super::props::color(raw)
}

/// The value at `index` of a part's property table.
pub(super) fn value<'f>(odt: &'f Odt, kind: Kind, part: Part, index: usize) -> Option<Value<'f>> {
    if let Part::Control(i) = part {
        let control = odt.body().ok()?.controls().ok()?.get(i as usize)?;
        return super::spec::controls::value(control, kind, index);
    }
    if let Part::Break(_, _, column) = part {
        return (index == 0).then_some(Value::Token(if column { "column" } else { "page" }));
    }
    let (body, view, parts) = view(odt).ok()?;
    match (kind, part) {
        (Kind::Header | Kind::Footer, Part::Region(region)) => {
            let region = view.regions().nth(region as usize)?;
            match index {
                0 => region.text().ok().map(|text| Value::Text(Cow::Owned(text))),
                1 => Some(Value::Token(region_type(region.kind()))),
                2 => text_value(region.master_name()),
                _ => {
                    use super::write::regions;
                    regions::value(region, &regions::shared(region), index)
                },
            }
        },
        (Kind::Numbering, _) => match index {
            0 | 1 => Some(int(view.definitions().len())),
            _ => None,
        },
        (Kind::AbstractNum, Part::List(list)) => {
            let style = view.definitions().nth(list as usize)?;
            match index {
                0 => Some(int(list as usize)),
                1 => Some(Value::Token(if style.levels().len() > 1 {
                    "multilevel"
                } else {
                    "singleLevel"
                })),
                2 => text_value(style.display_name().or_else(|| style.name())),
                3 => text_value(style.name()),
                _ => None,
            }
        },
        (Kind::Num, Part::List(list)) => match index {
            0 | 1 => Some(int(list as usize)),
            _ => None,
        },
        (Kind::Level, Part::Level(list, level)) => {
            let style = view.definitions().nth(list as usize)?;
            let entry = style.levels().nth(level as usize)?;
            level_value(entry, index)
        },
        (Kind::Ruby, Part::Ruby(i)) => {
            let rubies = parts.rubies.get()?;
            let ruby = rubies.annotations().get(i as usize)?;
            let properties = || rubies.properties(ruby.style_name());
            Some(match index {
                0 => Value::Text(Cow::Borrowed(ruby.base())),
                1 => Value::Text(Cow::Borrowed(ruby.text())),
                2 => Value::Text(Cow::Borrowed(ruby.style_name()?)),
                3 => Value::Text(Cow::Borrowed(ruby.text_style_name()?)),
                4 => Value::Token(properties().position?.as_str()),
                5 => Value::Token(properties().alignment?.as_str()),
                _ => return None,
            })
        },
        (Kind::Field, Part::Field(field)) => {
            let field = TextField::at(body, parts.fields.get(field as usize)?.clone())?;
            field_value(&field, index)
        },
        (Kind::Toc, Part::Toc(toc)) => {
            let toc = view.tables_of_contents().nth(toc as usize)?;
            match index {
                0 => toc
                    .outline_level()
                    .map(|level| Value::Text(Cow::Owned(format!("1-{level}")))),
                1 => text_value(toc.title()),
                2 => Some(Value::Bool(toc.links())),
                3 => Some(Value::Bool(toc.page_numbers())),
                4 => text_value(toc.name()),
                5 => toc
                    .leader()
                    .as_deref()
                    .and_then(toc_leader)
                    .map(Value::Token),
                _ => None,
            }
        },
        (Kind::Tab, Part::Tab(paragraph, tab)) => {
            let node = body.node(paragraph)?;
            let stops = litchi_odt::body::parts::tab_stops(node);
            tab_value(stops.get(tab as usize)?, index)
        },
        (Kind::Shape, Part::Shape(shape)) => shape_value(view.shapes().nth(shape as usize)?, index),
        (_, Part::Object(i)) => parts.objects.value(view, kind, i, index),
        (Kind::Equation, Part::Equation(equation)) => {
            let equation = parts.equations.get(equation as usize)?;
            let object = view.objects().nth(equation.object)?;
            match index {
                0 => equation
                    .latex
                    .as_deref()
                    .map(|latex| Value::Text(Cow::Borrowed(latex))),
                1 => Some(Value::Token(
                    if object.anchor_type().as_deref() == Some("as-char") {
                        "inline"
                    } else {
                        "display"
                    },
                )),
                2 => text_value(object.name()),
                3 => length(object.width().as_deref()),
                4 => length(object.height().as_deref()),
                _ => None,
            }
        },
        (Kind::Column, Part::Column(table, column)) => {
            let table = body.node(table)?;
            if table.kind() != LeafKind::Table {
                return None;
            }
            let column = view.columns(table).nth(column as usize)?;
            match index {
                0 => length(column.width().as_deref()),
                _ => None,
            }
        },
        _ => None,
    }
}

/// The DOCX `numFmt` of an ODF `style:num-format`.
pub(super) fn num_format(format: &str) -> Cow<'static, str> {
    Cow::Borrowed(match format {
        "1" => "decimal",
        "a" => "lowerLetter",
        "A" => "upperLetter",
        "i" => "lowerRoman",
        "I" => "upperRoman",
        "" => "none",
        other => return Cow::Owned(other.to_owned()),
    })
}

#[inline(never)]
pub(super) fn label_style_value(level: ListLevel<'_>, index: usize) -> Option<Value<'_>> {
    if !(8..=12).contains(&index) {
        return None;
    }
    if index == 8 {
        return text_value(level.character_font());
    }
    let style = level.character_style()?;
    super::props::character(style.resolved_properties().1, [6, 4, 5, 0, 1][index - 8])
}

#[inline(never)]
pub(super) fn level_value(level: ListLevel<'_>, index: usize) -> Option<Value<'_>> {
    direct_level_value(level, index).or_else(|| label_style_value(level, index))
}

fn direct_level_value<'a>(level: ListLevel<'a>, index: usize) -> Option<Value<'a>> {
    let number = level.kind() == ListLevelKind::Number;
    match index {
        0 => Some(int(usize::from(level.level().saturating_sub(1)))),
        1 => number.then(|| Value::Int(i64::from(level.start_value().unwrap_or(1)))),
        2 => Some(Value::Text(if number {
            num_format(level.num_format().as_deref().unwrap_or(""))
        } else if level.kind() == ListLevelKind::Image {
            Cow::Borrowed("picture")
        } else {
            Cow::Borrowed("bullet")
        })),
        3 => level_text(level).map(|text| Value::Text(Cow::Owned(text))),
        4 => level.text_align().and_then(|align| {
            Some(Value::Token(match &*align {
                "start" | "left" => "left",
                "center" => "center",
                "end" | "right" => "right",
                _ => return None,
            }))
        }),
        5 => level.label_followed_by().and_then(|follow| {
            Some(Value::Token(match &*follow {
                "listtab" => "tab",
                "space" => "space",
                "nothing" => "nothing",
                _ => return None,
            }))
        }),
        6 => match level.margin_left() {
            Some(margin) => twips(&margin).map(Value::Int),
            None => {
                let before = level.space_before().and_then(|value| twips(&value));
                let width = level.min_label_width().and_then(|value| twips(&value));
                match (before, width) {
                    (None, None) => None,
                    (before, width) => Some(Value::Int(
                        before.unwrap_or(0).saturating_add(width.unwrap_or(0)),
                    )),
                }
            },
        },
        7 => match level.text_indent() {
            Some(indent) => twips(&indent).map(|value| Value::Int(-value)),
            None => level
                .min_label_width()
                .and_then(|value| twips(&value))
                .map(Value::Int),
        },
        8 => text_value(level.font()),
        9 => level.font_size().and_then(|size| {
            Length::parse_in(&size, LengthContext::FontSize)
                .or_else(|_| Length::parse(&size))
                .ok()
                .map(Value::Length)
        }),
        10 => color(level.color().as_deref()),
        11 => level.bold().map(Value::Bool),
        12 => level.italic().map(Value::Bool),
        _ => None,
    }
}

/// A level's label in the DOCX `lvlText` form: `%N` for level N's number,
/// the levels a label shows joined by `.`, between the prefix and the
/// suffix; a bullet level's character.
fn level_text(level: ListLevel<'_>) -> Option<String> {
    let mut out = String::new();
    if let Some(prefix) = level.prefix() {
        out.push_str(&prefix);
    }
    match level.kind() {
        ListLevelKind::Number => {
            if level.num_format().as_deref() != Some("") {
                let own = level.level().max(1);
                let shown = level.display_levels().unwrap_or(1).clamp(1, own);
                for (position, number) in (own - shown + 1..=own).enumerate() {
                    if position > 0 {
                        out.push('.');
                    }
                    out.push('%');
                    out.push_str(&number.to_string());
                }
            }
        },
        ListLevelKind::Bullet => out.push_str(&level.bullet_char()?),
        _ => return None,
    }
    if let Some(suffix) = level.suffix() {
        out.push_str(&suffix);
    }
    Some(out)
}

/// The Word field type of an ODF field element, or the element name when
/// Word has no such field.
fn field_type<'a>(field: &TextField<'a>) -> Cow<'a, str> {
    let name = field.name();
    Cow::Borrowed(match name {
        "page-number" => "page",
        "page-count" => "numpages",
        "date" => "date",
        "time" => "time",
        "title" => "title",
        "subject" => "subject",
        "description" => "comments",
        "keywords" => "keywords",
        "initial-creator" | "author-name" => "author",
        "creator" => "lastsavedby",
        "creation-date" | "creation-time" => "createdate",
        "modification-date" | "modification-time" => "savedate",
        "print-date" | "print-time" => "printdate",
        "editing-duration" => "edittime",
        "editing-cycles" => "revnum",
        "word-count" => "numwords",
        "character-count" => "numchars",
        "file-name" => "filename",
        "template-name" => "template",
        "sequence" => "seq",
        "note-ref" => "noteref",
        "user-defined" => "docproperty",
        "database-display" => "mergefield",
        "conditional-text" => "if",
        "chapter" => "styleref",
        "bookmark-ref" | "reference-ref" | "sequence-ref" => {
            if field.attribute("reference-format").as_deref() == Some("page") {
                "pageref"
            } else {
                "ref"
            }
        },
        other => other,
    })
}

fn field_value<'a>(field: &TextField<'a>, index: usize) -> Option<Value<'a>> {
    match index {
        0 => Some(Value::Text(field_type(field))),
        1 => text_value(
            field
                .attribute("name")
                .or_else(|| field.attribute("ref-name")),
        ),
        2 => text_value(
            field
                .attribute("num-format")
                .or_else(|| field.attribute("data-style-name")),
        ),
        3 => Some(Value::Bool(
            field.attribute("fixed").as_deref() == Some("true"),
        )),
        4 => Some(Value::Bool(!field.text().is_empty())),
        5 => Some(Value::Text(Cow::Borrowed(field.name()))),
        _ => None,
    }
}

fn tab_value(stop: &TabStop<'_>, index: usize) -> Option<Value<'static>> {
    match index {
        0 => twips(stop.position()).map(Value::Int),
        1 => Some(Value::Token(tab_kind(stop))),
        2 => Some(Value::Token(tab_leader(stop))),
        _ => None,
    }
}
pub(super) fn tab_kind(stop: &TabStop<'_>) -> &'static str {
    match stop.kind() {
        "center" => "center",
        "right" => "right",
        "char" => "decimal",
        _ => "left",
    }
}
pub(crate) fn toc_leader(leader: &str) -> Option<&'static str> {
    Some(match leader {
        "" | " " => "none",
        "." => "dot",
        "-" => "hyphen",
        "_" => "underscore",
        "·" => "middleDot",
        _ => return None,
    })
}

pub(super) fn tab_leader(stop: &TabStop<'_>) -> &'static str {
    match (stop.leader_text(), stop.leader_style()) {
        (Some("."), _) => "dot",
        (Some("-"), _) => "hyphen",
        (Some("_"), _) => "underscore",
        (Some("·"), _) => "middleDot",
        (_, Some("dotted")) => "dot",
        (_, Some("dash" | "long-dash" | "dot-dash" | "dot-dot-dash")) => "hyphen",
        (_, Some("solid" | "wave")) => "underscore",
        _ => "none",
    }
}

/// The DOCX preset name of an ODF geometry.
fn geometry(raw: &str) -> Cow<'static, str> {
    Cow::Borrowed(match raw {
        "rect" | "rectangle" => "rect",
        "round-rectangle" => "roundRect",
        "ellipse" | "circle" => "ellipse",
        "isosceles-triangle" => "triangle",
        "right-triangle" => "rtTriangle",
        "diamond" => "diamond",
        "pentagon" => "pentagon",
        "hexagon" => "hexagon",
        "octagon" => "octagon",
        "parallelogram" => "parallelogram",
        "trapezoid" => "trapezoid",
        "line" => "line",
        "can" => "can",
        "cube" => "cube",
        "heart" => "heart",
        "smiley" => "smileyFace",
        "sun" => "sun",
        "moon" => "moon",
        "star4" => "star4",
        "star5" => "star5",
        "star6" => "star6",
        "star8" => "star8",
        "star12" => "star12",
        "star24" => "star24",
        "right-arrow" => "rightArrow",
        "left-arrow" => "leftArrow",
        "up-arrow" => "upArrow",
        "down-arrow" => "downArrow",
        other => return Cow::Owned(other.to_owned()),
    })
}

fn shape_value<'a>(shape: Shape<'a>, index: usize) -> Option<Value<'a>> {
    match index {
        0 => Some(Value::Text(geometry(&shape.geometry()))),
        1 => text_value(shape.name()),
        2 => length(shape.width().as_deref()),
        3 => length(shape.height().as_deref()),
        4 => length(shape.x().as_deref()),
        5 => length(shape.y().as_deref()),
        6 => shape.anchor_type().and_then(|anchor| {
            Some(Value::Token(match &*anchor {
                "paragraph" => "paragraph",
                "char" => "char",
                "as-char" => "as-char",
                "page" => "page",
                "frame" => "frame",
                _ => return None,
            }))
        }),
        7 => shape.wrap().and_then(|wrap| {
            Some(Value::Token(match &*wrap {
                "none" => "topAndBottom",
                "run-through" => "through",
                "parallel" | "dynamic" | "left" | "right" | "biggest" => "square",
                _ => return None,
            }))
        }),
        8 => {
            if shape.fill().as_deref() == Some("none") {
                return None;
            }
            color(shape.fill_color().as_deref())
        },
        9 => {
            if shape.stroke().as_deref() == Some("none") {
                return None;
            }
            color(shape.stroke_color().as_deref())
        },
        10 => length(shape.stroke_width().as_deref()),
        _ => None,
    }
}

/// Region `index` of the handle's part index.
pub(super) fn region(odt: &Odt, index: u32) -> Result<Option<litchi_odt::body::parts::Region<'_>>> {
    let (_, view, _) = view(odt)?;
    Ok(view.regions().nth(index as usize))
}

/// The tab stops of a paragraph or heading as leaf edits, in declaration
/// order, with each stop's position in twips.
pub(super) fn tab_edits(
    odt: &Odt,
    paragraph: NodeId,
) -> Result<Vec<(Option<i64>, litchi_odt::body::TabStopSpec)>> {
    let body = odt.body()?;
    let Some(node) = body.node(paragraph) else {
        return Ok(Vec::new());
    };
    litchi_odt::body::parts::tab_stops(node)
        .iter()
        .map(|stop| {
            let position = litchi_odf_common::value::parse_length(stop.position())
                .map_err(|error| core_error(error.into()))?;
            let mut edit = litchi_odt::body::TabStopSpec::new(position);
            edit.kind = stop
                .kind_attribute()
                .and_then(litchi_odf_common::value::TabStopType::parse);
            edit.leader_style = stop
                .leader_style()
                .and_then(litchi_odf_common::value::LineStyle::parse);
            edit.leader_text = single_char(stop.leader_text());
            edit.character = single_char(stop.character());
            Ok((twips(stop.position()), edit))
        })
        .collect()
}

/// The character of a one-character ODF attribute value.
fn single_char(value: Option<&str>) -> Option<char> {
    let mut chars = value?.chars();
    let first = chars.next()?;
    chars.next().is_none().then_some(first)
}

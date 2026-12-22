//! The element surface of legacy PowerPoint: slide comments,
//! table rows, cells and columns, hyperlinks, text runs, line breaks, the
//! theme, charts and equations.
//!
//! Each element is a value read from the native presentation projection when
//! the node is resolved; the node keeps it so `format` and `text` answer
//! without another parse. Writes go through the native primary edit
//! (`format::ppt::write`).

use std::borrow::Cow;
use std::sync::Arc;

use litchi_ppt::ParsedComment;

use super::node::{Node, ShapeItem, length, placed};
use super::spec::Kind;
use crate::Result;
use crate::format::group_space::GroupSpace;
use crate::node::{Preview, Value};

/// One element of the element surface.
#[derive(Clone)]
pub(crate) enum Element {
    /// A text-bearing object in a PowerPoint 95 or 4.0 slide.
    Legacy(super::legacy::Text),
    /// A slide comment: its slide, its zero-based position among the slide's
    /// comments, and the parsed comment.
    Comment {
        slide: usize,
        index: usize,
        comment: Arc<ParsedComment>,
    },
    /// A table row: the table shape and the zero-based row.
    Row {
        shape: ShapeItem,
        row: usize,
    },
    /// A table cell: the table shape, row and column.
    Cell {
        shape: ShapeItem,
        row: usize,
        column: usize,
    },
    /// A table column: the table shape and the zero-based column.
    Column {
        shape: ShapeItem,
        column: usize,
    },
    /// A click hyperlink of a shape (`run: None`) or of a text range (the
    /// UTF-16 range it covers).
    Hyperlink {
        shape: ShapeItem,
        run: Option<(usize, usize)>,
        click: Arc<litchi_ppt::hyperlink::Click>,
    },
    /// A text run: a piece of one paragraph with one character format.
    Run {
        shape: ShapeItem,
        paragraph: usize,
        run: usize,
        body: Arc<litchi_ppt::text_edit::TextRuns>,
        piece: Piece,
    },
    /// A line break (`\u{b}`) of one paragraph.
    LineBreak {
        shape: ShapeItem,
    },
    Animation {
        slide: usize,
        animation: super::animation::Animation,
    },
    Series {
        slide: usize,
        chart: Arc<ChartSummary>,
        index: usize,
    },
    Master(super::layout::Master),
    /// The presentation theme.
    Theme(Arc<litchi_ppt::theme::Theme>),
    /// An embedded chart of a slide.
    Chart {
        slide: usize,
        chart: Arc<ChartSummary>,
    },
    /// An equation object of a slide.
    Equation {
        slide: usize,
        equation: Arc<litchi_ppt::equation::Equation>,
    },
    /// An OLE object or media picture frame read as its element kind
    /// (`ole`, `video`, `audio` or `media`), with an OLE object's `ProgID`
    /// and whether it is linked.
    Frame {
        shape: ShapeItem,
        kind: Kind,
        program: Option<Arc<str>>,
        linked: bool,
    },
}

/// The frames of `kind` (`ole`, `video`, `audio`, `media`) among the direct
/// pictures of a slide or group's shape array, in source order.
pub(crate) fn frames(
    file: &super::Ppt,
    direct: &[litchi_ppt::shapes::ShapeEnum<'static>],
    kind: Kind,
) -> Result<Vec<(usize, Option<Arc<str>>, bool)>> {
    use litchi_ppt::shapes::{PictureFrameKind, ShapeEnum};
    let wanted = match kind {
        Kind::Ole => PictureFrameKind::OleObject,
        _ => PictureFrameKind::Media,
    };
    let mut out = Vec::new();
    let mut objects = None;
    let mut media = None;
    for (index, shape) in direct.iter().enumerate() {
        let ShapeEnum::Picture(picture) = shape else {
            continue;
        };
        if picture.frame_kind() != wanted {
            continue;
        }
        let id = picture.external_object_id();
        match kind {
            Kind::Ole => {
                if objects.is_none() {
                    objects = Some(file.reader()?.ole_objects()?);
                }
                let definition =
                    id.and_then(|id| {
                        objects
                            .as_ref()?
                            .as_ref()?
                            .objects
                            .iter()
                            .find_map(|object| match object {
                                litchi_ppt::embedded::object::ExternalObject::Object(
                                    definition,
                                ) if object.id() == id => Some(definition),
                                _ => None,
                            })
                    });
                out.push((
                    index,
                    definition
                        .and_then(|definition| definition.program_id.as_deref())
                        .map(Arc::from),
                    definition.is_some_and(|definition| {
                        matches!(
                            definition.kind,
                            litchi_ppt::embedded::object::ContainerKind::Linked(_)
                        )
                    }),
                ));
            },
            Kind::Media => out.push((index, None, false)),
            _ => {
                if media.is_none() {
                    media = Some(file.reader()?.external_media()?);
                }
                let movie = id.is_some_and(|id| {
                    media
                        .as_ref()
                        .and_then(Option::as_ref)
                        .is_some_and(|collection| {
                            collection.objects.iter().any(|object| {
                                object.id() == id
                                    && matches!(
                                        object,
                                        litchi_ppt::external_media::Object::Movie(_)
                                    )
                            })
                        })
                });
                if movie == (kind == Kind::Video) {
                    out.push((index, None, false));
                }
            },
        }
    }
    Ok(out)
}

/// The equations of the slide at `slide`, in drawing order.
pub(crate) fn slide_equations(
    file: &super::Ppt,
    slide: usize,
) -> Result<Vec<litchi_ppt::equation::Equation>> {
    Ok(file.reader()?.slide_equations(slide)?)
}

/// An equation's MTEF as LaTeX; `None` without the `equation` feature and
/// for MTEF that does not convert.
fn equation_latex(equation: &litchi_ppt::equation::Equation) -> Option<String> {
    #[cfg(feature = "equation")]
    {
        equation.latex(&litchi_equation::Limits::DEFAULT).ok()
    }
    #[cfg(not(feature = "equation"))]
    {
        let _ = equation;
        None
    }
}

fn base64_encode(bytes: &[u8]) -> String {
    use base64::Engine as _;
    base64::engine::general_purpose::STANDARD.encode(bytes)
}

/// What a chart node reads: its frame and its first chart substream.
#[derive(Debug)]
pub(crate) struct ChartSummary {
    pub(super) frame_index: Option<usize>,
    zorder: Option<usize>,
    shape_id: u32,
    alt: Option<String>,
    name: Option<String>,
    pub(super) bounds: Option<(i32, i32, i32, i32)>,
    program: Option<String>,
    pub(super) info: litchi_ppt::chart::Info,
    pub(super) settings: Vec<Option<Value<'static>>>,
    pub(super) series: Option<Vec<Series>>,
    chart_type: Option<&'static str>,
    title: Option<String>,
}

#[derive(Debug)]
pub(super) struct Series {
    pub(super) name: Option<String>,
    pub(super) categories: u16,
    pub(super) values: u16,
    pub(super) points: [Option<String>; 2],
}

/// The PPTX `chartType` name of an MS-OGRAPH chart group family.
fn chart_type(family: litchi_ppt::chart::semantic::Family) -> &'static str {
    use litchi_ppt::chart::semantic::Family;
    let stacked = |stacked: bool, percent: bool, name: &'static [&'static str; 3]| {
        if percent {
            name[2]
        } else if stacked {
            name[1]
        } else {
            name[0]
        }
    };
    match family {
        Family::Bar { flags, .. } if flags & 0x0001 != 0 => stacked(
            flags & 0x0002 != 0,
            flags & 0x0004 != 0,
            &["bar", "stackedBar", "percentStackedBar"],
        ),
        Family::Bar { flags, .. } => stacked(
            flags & 0x0002 != 0,
            flags & 0x0004 != 0,
            &["column", "stackedColumn", "percentStackedColumn"],
        ),
        Family::Line { flags } => stacked(
            flags & 0x0001 != 0,
            flags & 0x0002 != 0,
            &["line", "stackedLine", "percentStackedLine"],
        ),
        Family::Area { flags } => stacked(
            flags & 0x0001 != 0,
            flags & 0x0002 != 0,
            &["area", "stackedArea", "percentStackedArea"],
        ),
        Family::Pie { hole, .. } if hole > 0 => "doughnut",
        Family::Pie { .. } => "pie",
        Family::OfPie { options } => match options.kind() {
            litchi_ograph::record::of_pie::Kind::Pie => "pieOfPie",
            litchi_ograph::record::of_pie::Kind::Bar => "barOfPie",
        },
        Family::Scatter { flags, .. } if flags & 0x0001 != 0 => "bubble",
        Family::Scatter { .. } => "scatter",
        Family::Radar { .. } => "radar",
        Family::Surface { .. } => "surface",
    }
}

/// The charts of the slide at `slide`, in inventory order.
pub(crate) fn slide_charts(file: &super::Ppt, slide: usize) -> Result<Vec<ChartSummary>> {
    let reader = file.reader()?;
    let inventory = litchi_ppt::chart::on_slide(reader, slide + 1)?;
    let shapes = match reader.slide_at(slide)? {
        Some(selected) => selected.shared_shapes()?,
        None => return Ok(Vec::new()),
    };
    let mut out = Vec::new();
    // Keep every existing ordinal. Append frames with extra OLE streams
    // (notably OlePres) after the strict standalone inventory.
    let charts = inventory
        .on_slide(slide + 1)
        .map(|c| (c.info(), c.kind(), Some(c)));
    let others = inventory.failures().map(|f| (f.info(), f.kind(), None));
    for (info, kind, chart) in charts.chain(others) {
        let Some(frame) = info.frame() else {
            continue;
        };
        let frame_index = shapes.iter().position(|shape| shape.id() == frame.shape());
        let shape = frame_index.map(|i| &shapes[i]);
        let bounds = match shape {
            Some(litchi_ppt::shapes::ShapeEnum::Picture(picture)) => {
                let properties = picture.properties();
                Some((
                    properties.x,
                    properties.y,
                    properties.width,
                    properties.height,
                ))
            },
            _ => None,
        };
        let graph = if kind == litchi_ppt::chart::Kind::Graph {
            let book;
            let source = if let Some(g) = chart.and_then(|c| c.as_graph()) {
                Some(g.book())
            } else {
                book = litchi_ppt::chart::graph_book(reader, info.persist_id()).ok();
                book.as_ref()
            };
            source.and_then(super::chart::read)
        } else {
            None
        };
        let semantic = chart
            .filter(|_| graph.is_none())
            .and_then(|c| c.semantic_chart(0).ok().flatten());
        let mut summary = ChartSummary {
            frame_index,
            zorder: shape.and_then(|s| s.source_index()).map(|i| i + 1),
            program: info.program().map(str::to_owned),
            info: info.clone(),
            settings: Vec::new(),
            series: semantic.as_ref().map(|model| {
                model
                    .series()
                    .iter()
                    .map(|s| Series {
                        name: s
                            .ai
                            .get(litchi_ppt::chart::semantic::Role::Name)
                            .text()
                            .map(str::to_owned),
                        points: [None, None],
                        categories: s.category_count.get(),
                        values: s.value_count.get(),
                    })
                    .collect()
            }),
            shape_id: frame.shape(),
            alt: shape.and_then(|p| p.description()).map(str::to_owned),
            name: shape.and_then(super::node::shape_name).map(str::to_owned),
            bounds,
            chart_type: semantic
                .as_ref()
                .and_then(|chart| chart.groups().first())
                .map(|group| chart_type(group.family)),
            title: semantic.and_then(|chart| chart.title().map(str::to_owned)),
        };
        if let Some((plot, settings)) = graph {
            summary.settings = settings;
            summary.chart_type = plot.families.first().copied().map(chart_type);
            summary.series = Some(super::chart::series(&plot));
            summary.title = plot.title.or(summary.title);
        }
        out.push(summary);
    }
    Ok(out)
}

/// One run piece: its UTF-16 range in the body and its character format's
/// index among the body's runs.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct Piece {
    pub(crate) start: usize,
    pub(crate) end: usize,
    pub(crate) format: usize,
}

/// The run pieces of one paragraph: its text between line breaks, cut at
/// character-run boundaries. A paragraph is the text between `\r` marks;
/// its mark belongs to no run, as a PPTX paragraph's end properties.
pub(crate) fn pieces(body: &litchi_ppt::text_edit::TextRuns, paragraph: usize) -> Vec<Piece> {
    let Some((part, range)) = litchi_ppt::text_edit::paragraphs(body.text()).nth(paragraph) else {
        return Vec::new();
    };
    let mut out = Vec::new();
    let mut segment = range.start;
    for line in part.split('\u{b}') {
        let offset = segment + line.encode_utf16().count();
        for (format, run) in body.runs().iter().enumerate() {
            let piece_start = segment.max(run.start);
            let piece_end = offset.min(run.start + run.length);
            if piece_start < piece_end {
                out.push(Piece {
                    start: piece_start,
                    end: piece_end,
                    format,
                });
            }
        }
        segment = offset + 1;
    }
    out
}

/// The number of line breaks in an already selected paragraph.
pub(crate) fn line_breaks(text: &str) -> usize {
    text.matches('\u{b}').count()
}

/// The values one element's `format` projection answers, in its property
/// table's order.
pub(crate) struct Values<'a> {
    values: Vec<Option<Value<'a>>>,
}

impl<'a> Values<'a> {
    pub(crate) fn get(&self, index: usize) -> Option<Value<'a>> {
        self.values.get(index).cloned().flatten()
    }
}

impl Element {
    pub(crate) const fn kind(&self) -> Kind {
        match self {
            Self::Legacy(text) => text.kind,
            Self::Comment { .. } => Kind::Comment,
            Self::Row { .. } => Kind::Row,
            Self::Cell { .. } => Kind::Cell,
            Self::Column { .. } => Kind::Col,
            Self::Hyperlink { .. } => Kind::Hyperlink,
            Self::Run { .. } => Kind::Run,
            Self::LineBreak { .. } => Kind::LineBreak,
            Self::Animation { .. } => Kind::Animation,
            Self::Series { .. } => Kind::Series,
            Self::Master(m) => m.kind,
            Self::Theme(_) => Kind::Theme,
            Self::Chart { .. } => Kind::Chart,
            Self::Equation { .. } => Kind::Equation,
            Self::Frame { kind, .. } => *kind,
        }
    }

    pub(crate) const fn slide(&self) -> Option<usize> {
        match self {
            Self::Legacy(text) => Some(text.slide),
            Self::Comment { slide, .. } => Some(*slide),
            Self::Row { shape, .. }
            | Self::Cell { shape, .. }
            | Self::Column { shape, .. }
            | Self::Hyperlink { shape, .. }
            | Self::Run { shape, .. }
            | Self::LineBreak { shape, .. }
            | Self::Frame { shape, .. } => Some(shape.slide),
            Self::Animation { slide, .. }
            | Self::Series { slide, .. }
            | Self::Chart { slide, .. }
            | Self::Equation { slide, .. } => Some(*slide),
            Self::Theme(_) | Self::Master(_) => None,
        }
    }

    pub(crate) const fn shape_item(&self) -> Option<&ShapeItem> {
        match self {
            Self::Legacy(_) | Self::Comment { .. } => None,
            Self::Row { shape, .. }
            | Self::Cell { shape, .. }
            | Self::Column { shape, .. }
            | Self::Hyperlink { shape, .. }
            | Self::Run { shape, .. }
            | Self::LineBreak { shape, .. }
            | Self::Frame { shape, .. } => Some(shape),
            Self::Animation { .. }
            | Self::Series { .. }
            | Self::Theme(_)
            | Self::Master(_)
            | Self::Chart { .. }
            | Self::Equation { .. } => None,
        }
    }

    pub(crate) fn text<'n>(&'n self, node: &'n Node<'_>) -> Result<Option<Cow<'n, str>>> {
        Ok(match self {
            Self::Legacy(text) => text.text(node.file()).map(Cow::Borrowed),
            Self::Comment { comment, .. } => Some(Cow::Borrowed(comment.text.as_str())),
            Self::Cell { row, column, .. } => table(node)?
                .cell(*row, *column)
                .map(|text| Cow::Owned(text.to_owned())),
            Self::Run { body, piece, .. } => Some(Cow::Owned(String::from_utf16_lossy(
                &body.text().encode_utf16().collect::<Vec<_>>()[piece.start..piece.end],
            ))),
            Self::Row { .. }
            | Self::Column { .. }
            | Self::Hyperlink { .. }
            | Self::LineBreak { .. }
            | Self::Frame { .. }
            | Self::Theme(_)
            | Self::Master(_) => None,
            Self::Animation { .. } => None,
            Self::Series { chart, index, .. } => chart
                .series
                .as_ref()
                .and_then(|list| list.get(*index))
                .and_then(|series| series.name.as_deref())
                .map(Cow::Borrowed),
            Self::Chart { chart, .. } => chart.title.as_deref().map(Cow::Borrowed),
            Self::Equation { equation, .. } => equation_latex(equation).map(Cow::Owned),
        })
    }

    pub(crate) fn preview<'n>(&'n self, node: &'n Node<'_>) -> Result<Option<Preview<'n>>> {
        Ok(self.text(node)?.map(Preview::Prefix))
    }

    pub(crate) fn child_count(&self, node: &Node<'_>) -> Result<usize> {
        Ok(match self {
            Self::Row { .. } => table(node)?.columns(),
            Self::Legacy(text) => text.children(node).map_or(0, Iterator::count),
            Self::Comment { .. }
            | Self::Cell { .. }
            | Self::Column { .. }
            | Self::Hyperlink { .. }
            | Self::LineBreak { .. }
            | Self::Theme(_)
            | Self::Master(_)
            | Self::Frame { .. }
            | Self::Animation { .. }
            | Self::Series { .. }
            | Self::Chart { .. }
            | Self::Equation { .. } => 0,
            Self::Run { .. } => usize::from(run_click(node)?.is_some()),
        })
    }

    pub(crate) fn values<'n>(
        &'n self,
        node: &'n Node<'_>,
        include_defaults: bool,
    ) -> Result<Values<'n>> {
        let props = self.kind().spec().props;
        let values = match self {
            Self::Legacy(text) => props
                .iter()
                .map(|p| text.value(node.file(), p.name))
                .collect(),
            Self::Comment { comment, .. } => props
                .iter()
                .map(|prop| comment_value(comment, prop.name))
                .collect(),
            Self::Row { row, .. } => {
                let table = table(node)?;
                let heights = table.row_heights();
                props
                    .iter()
                    .enumerate()
                    .map(|(index, prop)| match prop.name {
                        "height" => heights.get(*row).copied().map(length),
                        _ => table
                            .cell(*row, index - 1)
                            .map(|s| Value::Text(Cow::Borrowed(s))),
                    })
                    .collect()
            },
            Self::Column { column, .. } => {
                let widths = table(node)?.column_widths();
                props
                    .iter()
                    .map(|prop| match prop.name {
                        "width" => widths.get(*column).copied().map(length),
                        _ => None,
                    })
                    .collect()
            },
            Self::Cell { shape, row, column } => {
                let table = table(node)?;
                let span = table.cell_span(*row, *column);
                let (style, paragraph) = if let Some(id) = table.cell_shape_id(*row, *column) {
                    let slide = node
                        .file()
                        .reader()?
                        .slide_at(shape.slide)?
                        .ok_or_else(|| {
                            crate::Error::new(
                                crate::Code::PathNotFound,
                                "the table slide is missing",
                            )
                        })?;
                    (
                        super::node::visual::ShapeStyle::read(&slide, id, node.file().reader()?)?,
                        super::node::visual::ParagraphStyle::read(
                            &slide,
                            None,
                            id,
                            None,
                            node.file(),
                            include_defaults,
                        )?,
                    )
                } else {
                    Default::default()
                };
                props
                    .iter()
                    .map(|prop| {
                        let (cols, rows) = span?;
                        match prop.name {
                            "colspan" if cols > 1 => Some(super::node::count(cols)),
                            "rowspan" if rows > 1 => Some(super::node::count(rows)),
                            _ => style
                                .value(prop.name)
                                .or_else(|| paragraph.value(prop.name)),
                        }
                    })
                    .collect()
            },
            Self::LineBreak { .. } => Vec::new(),
            Self::Frame {
                program, linked, ..
            } => {
                let picture = node.shape();
                props
                    .iter()
                    .map(|prop| match prop.name {
                        "zorder" => picture
                            .and_then(|s| s.source_index())
                            .map(|i| super::node::count(i + 1)),
                        "id" => picture.map(|shape| Value::Int(i64::from(shape.id()))),
                        "alt" => picture
                            .and_then(|p| p.description())
                            .map(|s| Value::Text(Cow::Borrowed(s))),
                        "name" => picture
                            .and_then(super::node::shape_name)
                            .map(|name| Value::Text(Cow::Borrowed(name))),
                        "progId" => program
                            .as_deref()
                            .map(|program| Value::Text(Cow::Borrowed(program))),
                        "linked" => program.as_ref().map(|_| Value::Bool(*linked)),
                        "x" => node.placed_bound(0),
                        "y" => node.placed_bound(1),
                        "width" => node.placed_bound(2),
                        "height" => node.placed_bound(3),
                        _ => None,
                    })
                    .collect()
            },
            Self::Animation { animation, .. } => {
                props.iter().map(|p| animation.value(p.name)).collect()
            },
            Self::Series { chart, index, .. } => props
                .iter()
                .map(|p| {
                    let series = chart.series.as_ref()?.get(*index)?;
                    match p.name {
                        "name" => series
                            .name
                            .as_deref()
                            .map(|s| Value::Text(Cow::Borrowed(s))),
                        "values" => series.points[1].as_deref().map(Value::from),
                        "categories" => series.points[0].as_deref().map(Value::from),
                        "valueCount" => Some(Value::Int(i64::from(series.values))),
                        "categoryCount" => Some(Value::Int(i64::from(series.categories))),
                        _ => None,
                    }
                })
                .collect(),
            Self::Chart { chart, .. } => props
                .iter()
                .enumerate()
                .map(|(i, prop)| match prop.name {
                    "zorder" => chart.zorder.map(super::node::count),
                    "id" => Some(Value::Int(i64::from(chart.shape_id))),
                    "alt" => chart.alt.as_deref().map(|s| Value::Text(Cow::Borrowed(s))),
                    "name" => chart
                        .name
                        .as_deref()
                        .map(|name| Value::Text(Cow::Borrowed(name))),
                    "x" => chart.bounds.map(|bounds| length(bounds.0)),
                    "y" => chart.bounds.map(|bounds| length(bounds.1)),
                    "width" => chart.bounds.map(|bounds| length(bounds.2)),
                    "height" => chart.bounds.map(|bounds| length(bounds.3)),
                    "chartType" => chart.chart_type.map(Value::Token),
                    "progId" => chart
                        .program
                        .as_deref()
                        .map(|s| Value::Text(Cow::Borrowed(s))),
                    "objectId" => Some(Value::Int(i64::from(chart.info.object_id()))),
                    "persistId" => Some(Value::Int(i64::from(chart.info.persist_id()))),
                    "seriesCount" => chart
                        .series
                        .as_ref()
                        .map(|series| super::node::count(series.len())),
                    "title" => chart
                        .title
                        .as_deref()
                        .map(|title| Value::Text(Cow::Borrowed(title))),
                    "categories" => {
                        let series = chart.series.as_ref()?;
                        let labels = series.first()?.points[0].as_deref()?;
                        series
                            .iter()
                            .all(|s| s.points[0].as_deref() == Some(labels))
                            .then(|| Value::from(labels))
                    },
                    _ => chart.settings.get(i.checked_sub(14)?).cloned().flatten(),
                })
                .collect(),
            Self::Master(master) => props.iter().map(|prop| master.value(prop.name)).collect(),
            Self::Theme(theme) => props
                .iter()
                .map(|prop| theme_value(theme, prop.name))
                .collect(),
            Self::Equation { slide, equation } => {
                let bounds = equation.bounds().map(|bounds| {
                    (
                        bounds.left,
                        bounds.top,
                        i32::try_from(bounds.width()).ok(),
                        i32::try_from(bounds.height()).ok(),
                    )
                });
                // A grouped frame's anchor is in its group's child space.
                let space = if equation.is_grouped() {
                    match node.file().reader()?.slide_at(*slide)? {
                        Some(selected) => super::node::shape_id_space(
                            &selected.shared_shapes()?,
                            equation.shape_id(),
                        ),
                        None => GroupSpace::IDENTITY,
                    }
                } else {
                    GroupSpace::IDENTITY
                };
                let place = |axis: usize| {
                    let (left, top, width, height) = bounds?;
                    match (width, height) {
                        (Some(width), Some(height)) => {
                            Some(placed(space, (left, top, width, height), axis))
                        },
                        // An extent outside the native range reads as
                        // absent; the origin still maps.
                        _ => (axis < 2).then(|| placed(space, (left, top, 0, 0), axis)),
                    }
                };
                props
                    .iter()
                    .map(|prop| match prop.name {
                        "id" => Some(Value::Int(i64::from(equation.shape_id()))),
                        "latex" => {
                            equation_latex(equation).map(|latex| Value::Text(Cow::Owned(latex)))
                        },
                        "mtef" => equation
                            .equation_native()
                            .ok()
                            .map(|native| Value::Text(Cow::Owned(base64_encode(&native)))),
                        "error" => equation
                            .equation_native()
                            .err()
                            .map(|error| Value::Text(Cow::Owned(error.reason().to_owned()))),
                        "progId" => equation
                            .program_id()
                            .map(|program| Value::Text(Cow::Borrowed(program))),
                        "x" => place(0),
                        "y" => place(1),
                        "width" => place(2),
                        "height" => place(3),
                        _ => None,
                    })
                    .collect()
            },
            Self::Run { body, piece, .. } => {
                let reader = node.file().reader()?;
                let Some(slide) =
                    reader.slide_at(node.slide_position().ok_or_else(super::node::vanished)?)?
                else {
                    return Err(super::node::vanished());
                };
                let range = piece.start..piece.end;
                let style = body
                    .common_style(reader, &slide, range.clone())
                    .unwrap_or_default();
                let (format, _) = CharacterStyle::common(body, range, &style, include_defaults);
                let (font, east_asian) = fonts(node.file(), &style)?;
                let click = run_click(node)?
                    .filter(|((start, end), _)| *start == piece.start && *end == piece.end);
                props
                    .iter()
                    .map(|prop| {
                        if super::spec::is_link_key(prop.name) {
                            return link_value(click.as_ref().map(|(_, c)| c), prop.name);
                        }
                        run_value(&format, font.as_deref(), east_asian.as_deref(), prop.name)
                    })
                    .collect()
            },
            Self::Hyperlink { click, .. } => props
                .iter()
                .map(|prop| match prop.name {
                    "link" => Some(Value::Text(link_text(&click.target))),
                    "tooltip" => click
                        .tooltip
                        .as_deref()
                        .map(|tooltip| Value::Text(Cow::Borrowed(tooltip))),
                    _ => None,
                })
                .collect(),
        };
        Ok(Values { values })
    }
}

fn comment_value<'a>(comment: &'a ParsedComment, key: &str) -> Option<Value<'a>> {
    match key {
        "text" => Some(Value::Text(Cow::Borrowed(comment.text.as_str()))),
        "author" => Some(Value::Text(Cow::Borrowed(comment.author.as_str()))),
        "initials" => Some(Value::Text(Cow::Borrowed(comment.initials.as_str()))),
        "index" => Some(Value::Int(i64::from(comment.index))),
        "date" => comment_date(comment).map(|date| Value::Text(Cow::Owned(date))),
        "x" => Some(length(comment.x)),
        "y" => Some(length(comment.y)),
        _ => None,
    }
}

/// The comment's `SYSTEMTIME` as `YYYY-MM-DDTHH:MM:SS.fff`; an all-zero date
/// (no creation time) reads as absent.
fn comment_date(comment: &ParsedComment) -> Option<String> {
    (comment.year != 0).then(|| {
        litchi_ppt::comments::DateTime {
            year: comment.year,
            month: comment.month,
            day: comment.day,
            hour: comment.hour,
            minute: comment.minute,
            second: comment.second,
            millisecond: comment.millisecond,
        }
        .to_string()
    })
}

/// A slide's comments, read from the native slide.
pub(crate) fn slide_comments(file: &super::Ppt, slide: usize) -> Result<Vec<ParsedComment>> {
    let selected = file.reader()?.slide_at(slide)?.ok_or_else(|| {
        crate::Error::new(
            crate::Code::InternalError,
            format!("slide {} vanished from the catalog", slide + 1),
        )
        .with_format(litchi_core::FileFormat::Ppt)
    })?;
    Ok(selected.comments()?)
}

/// The native table behind a table, row, cell or column node.
pub(crate) fn table<'n>(
    node: &'n Node<'_>,
) -> Result<&'n litchi_ppt::shapes::shape_enum::TableShape> {
    node.shape()
        .and_then(litchi_ppt::shapes::ShapeEnum::as_table)
        .ok_or_else(|| {
            crate::Error::new(
                crate::Code::InternalError,
                "table vanished from the native scene",
            )
            .with_format(litchi_core::FileFormat::Ppt)
        })
}

/// The PPTX `link` readback of a click target.
pub(crate) fn link_text(target: &litchi_ppt::hyperlink::Target) -> Cow<'_, str> {
    use litchi_ppt::hyperlink::{InteractionJump, Target};
    match target {
        Target::Url(url) => Cow::Borrowed(url.as_str()),
        Target::Slide(position) => Cow::Owned(format!("slide[{}]", position.get() + 1)),
        Target::Jump(jump) => Cow::Borrowed(match jump {
            InteractionJump::FirstSlide => "firstslide",
            InteractionJump::LastSlide => "lastslide",
            InteractionJump::NextSlide => "nextslide",
            InteractionJump::PreviousSlide => "previousslide",
            InteractionJump::EndShow => "endshow",
            InteractionJump::LastSlideViewed => "lastslideviewed",
            InteractionJump::None => "none",
        }),
    }
}

/// The click hyperlink of a shape node, or `None`.
pub(crate) fn shape_click(node: &Node<'_>) -> Result<Option<litchi_ppt::hyperlink::Click>> {
    let (Some(shape), Some(item)) = (node.shape(), node.shape_item()) else {
        return Ok(None);
    };
    if !matches!(
        item.kind,
        Kind::Shape | Kind::Picture | Kind::Group | Kind::Placeholder
    ) {
        return Ok(None);
    }
    Ok(node.file().reader()?.shape_click(item.slide, shape.id())?)
}

pub(super) fn link_value(
    click: Option<&litchi_ppt::hyperlink::Click>,
    key: &str,
) -> Option<Value<'static>> {
    let click = click?;
    match key {
        "link" => Some(Value::Text(Cow::Owned(
            link_text(&click.target).into_owned(),
        ))),
        "tooltip" => click.tooltip.clone().map(|t| Value::Text(Cow::Owned(t))),
        _ => None,
    }
}

/// Local character settings exposed by both run and paragraph projections.
#[derive(Clone, Copy, Default)]
pub(super) struct CharacterStyle {
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<bool>,
    size: Option<i16>,
    rgb: Option<[u8; 3]>,
    baseline: Option<i16>,
}

impl CharacterStyle {
    pub(super) fn common(
        body: &litchi_ppt::text_edit::TextRuns,
        range: std::ops::Range<usize>,
        s: &litchi_ppt::text_edit::TextStyle,
        include_defaults: bool,
    ) -> (Self, u32) {
        let masks = if include_defaults {
            u32::MAX
        } else {
            body.runs()
                .iter()
                .filter(|r| r.start < range.end && r.start + r.length > range.start)
                .fold(0, |m, r| m | r.format.masks())
        };
        let cf = s.character;
        (
            Self {
                bold: cf.bold.filter(|v| *v || masks & 1 != 0),
                italic: cf.italic.filter(|v| *v || masks & 2 != 0),
                underline: cf.underline.filter(|v| *v || masks & 4 != 0),
                size: cf.size.and_then(|n| i16::try_from(n).ok()),
                baseline: s.baseline.filter(|v| *v != 0 || masks & 0x80000 != 0),
                rgb: cf.color,
            },
            masks,
        )
    }

    pub(super) fn value(&self, key: &str) -> Option<Value<'static>> {
        match key {
            "baseline" => self
                .baseline
                .map(|v| Value::Text(Cow::Owned(format!("{v}%")))),
            "superscript" => self.baseline.map(|v| Value::Bool(v > 0)),
            "subscript" => self.baseline.map(|v| Value::Bool(v < 0)),
            "bold" => self.bold.map(Value::Bool),
            "italic" => self.italic.map(Value::Bool),
            "underline" => self
                .underline
                .map(|on| Value::Token(if on { "single" } else { "none" })),
            "size" => self
                .size
                .map(|n| Value::Length(crate::value::Length::from_points(i32::from(n)))),
            "color" => self
                .rgb
                .map(|[r, g, b]| Value::Color(crate::value::Color::rgb(r, g, b))),
            _ => None,
        }
    }
}

pub(super) fn fonts(
    file: &super::Ppt,
    format: &litchi_ppt::text_edit::TextStyle,
) -> Result<(Option<String>, Option<String>)> {
    if format.font.is_none() && format.east_asian_font.is_none() {
        return Ok((None, None));
    }
    let fonts = file.reader()?.base_fonts()?;
    let name = |index| {
        fonts
            .as_ref()
            .and_then(|base| base.get(index))
            .map(|f| f.name.clone())
    };
    Ok((
        format.font.and_then(name),
        format.east_asian_font.and_then(name),
    ))
}

fn run_value<'a>(
    format: &CharacterStyle,
    font: Option<&str>,
    east_asian: Option<&str>,
    key: &str,
) -> Option<Value<'a>> {
    if key == "font.ea" {
        east_asian.map(|s| Value::Text(Cow::Owned(s.to_owned())))
    } else if key == "font.latin" || key == "font" {
        font.map(|f| Value::Text(Cow::Owned(f.to_owned())))
    } else {
        format.value(key)
    }
}

/// The text runs of a shape node's text body, or `None`.
pub(crate) fn shape_runs(node: &Node<'_>) -> Result<Option<Arc<litchi_ppt::text_edit::TextRuns>>> {
    let (Some(shape), Some(item)) = (node.shape(), node.shape_item()) else {
        return Ok(None);
    };
    if item.kind != Kind::Shape {
        return Ok(None);
    }
    Ok(node
        .file()
        .reader()?
        .shared_shape_text_runs(item.slide, shape.id())?)
}

/// The click hyperlink of a run node: the text link whose range holds the
/// run's start, with that range.
pub(crate) fn run_click(
    node: &Node<'_>,
) -> Result<Option<((usize, usize), litchi_ppt::hyperlink::Click)>> {
    let Some(Element::Run { body, piece, .. }) = node.element_item() else {
        return Ok(None);
    };
    for link in body.links() {
        if link.start <= piece.start && piece.start < link.end {
            if let Some(click) = node.file().reader()?.resolve_click(&link.interaction)? {
                return Ok(Some(((link.start, link.end), click)));
            }
        }
    }
    Ok(None)
}

fn theme_value<'a>(theme: &'a litchi_ppt::theme::Theme, key: &str) -> Option<Value<'a>> {
    let slot = match key {
        "hyperlink" => Some("hlink"),
        "followedhyperlink" => Some("folHlink"),
        other if litchi_ppt::theme::COLOR_SLOTS.contains(&other) => Some(other),
        _ => None,
    };
    if let Some(slot) = slot {
        return theme
            .color(slot)
            .map(|[red, green, blue]| Value::Color(crate::value::Color::rgb(red, green, blue)));
    }
    let text = |value: &'a Option<String>| {
        value
            .as_deref()
            .map(|text| Value::Text(Cow::Borrowed(text)))
    };
    match key {
        "headingFont" => text(&theme.major.latin),
        "bodyFont" => text(&theme.minor.latin),
        "headingFont.ea" => text(&theme.major.east_asian),
        "bodyFont.ea" => text(&theme.minor.east_asian),
        "headingFont.cs" => text(&theme.major.complex),
        "bodyFont.cs" => text(&theme.minor.complex),
        "name" => text(&theme.name),
        _ => None,
    }
}

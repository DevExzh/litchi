//! Typed read nodes for legacy PowerPoint presentations.
//!
//! The legacy reader owns a catalog and lazily parses each slide's native
//! shape array.  A node keeps only the handle, its positional address, and an
//! `Arc` around the native shape selected from that array.  This gives the
//! resolver and the node view one stable object without retaining a whole
//! presentation scene for an unrelated sibling.

mod cell;
pub(super) use cell::CellText;

#[path = "visual.rs"]
pub(super) mod visual;
pub(super) use visual::transition;

use crate::vocab::ElementKind;
use std::borrow::Cow;
use std::fmt;
use std::sync::Arc;

use litchi_core::{FileFormat, Position};
use litchi_ppt::shapes::shape::{Shape, ShapeProperties};
use litchi_ppt::shapes::{PictureFrameKind, ShapeEnum};

use super::Ppt;
use super::children::Children;
use super::elements::{Element, Values};
use super::spec::Kind;
use crate::Code;
use crate::error::{Error, Result};
use crate::format::group_space::{self, GroupSpace};
use crate::node::{
    Children as ViewChildren, Format, NodePath, PathStep, Preview, Project, Source, Value,
    ViewOptions,
};
use crate::path::navigate::KindSet;
use crate::value::Length;

const UNTITLED: &str = "(untitled)";

/// A node in a legacy PowerPoint presentation.
#[derive(Clone)]
pub struct Node<'f> {
    file: &'f Ppt,
    item: Item,
    pub(super) steps: Arc<[PathStep<'static>]>,
}

fn child_steps(parent: &[PathStep<'static>], child: PathStep<'static>) -> Arc<[PathStep<'static>]> {
    parent
        .iter()
        .cloned()
        .chain(std::iter::once(child))
        .collect()
}

/// The native-backed element carried by a node.
#[derive(Clone)]
pub(crate) enum Item {
    Presentation,
    Slide(SlideItem),
    Shape(ShapeItem),
    /// A slide's speaker notes: the notes page's text.
    Notes(NotesItem),
    /// One paragraph of a text shape: the text between paragraph marks.
    Paragraph(ParagraphItem),
    /// An element of the element surface (comments, table rows, cells
    /// and columns, hyperlinks, runs, line breaks, the theme, charts).
    Element(Box<Element>),
}

/// A slide's speaker notes, read once when the node is resolved.
#[derive(Clone)]
pub(crate) struct NotesItem {
    pub(crate) slide: usize,
    pub(crate) text: Arc<str>,
}

/// A paragraph of a text shape: the shape it belongs to and its zero-based
/// index among the shape's original native paragraphs, including leading
/// blank paragraphs. Shape text for bulk extraction can be trimmed.
#[derive(Clone)]
pub(crate) struct ParagraphItem {
    pub(crate) shape: ShapeItem,
    pub(crate) cell: Option<Arc<CellText>>,
    pub(crate) index: usize,
    bytes: std::ops::Range<usize>,
}

/// A catalog position.  Slide positions are zero-based internally and are
/// rendered one-based by [`PathStep`].
#[derive(Clone, Copy)]
pub(crate) struct SlideItem {
    pub(crate) position: usize,
}

/// A shape and its position in the shared native shape array.
#[derive(Clone)]
pub(crate) struct ShapeItem {
    pub(crate) slide: usize,
    pub(crate) kind: Kind,
    pub(crate) source: Arc<[ShapeEnum<'static>]>,
    pub(crate) path: Arc<[usize]>,
}

impl<'f> Node<'f> {
    /// Construct the presentation root.
    pub(crate) fn root(file: &'f Ppt) -> Self {
        Self {
            file,
            item: Item::Presentation,
            steps: Arc::from(Vec::<PathStep<'static>>::new().into_boxed_slice()),
        }
    }

    /// Construct a slide at its zero-based catalog position.
    pub(crate) fn slide_node(file: &'f Ppt, position: usize) -> Self {
        Self {
            file,
            item: Item::Slide(SlideItem { position }),
            steps: Arc::from(
                vec![PathStep::at("slide", Position::new(position))].into_boxed_slice(),
            ),
        }
    }

    /// Construct a shape under `parent_steps`.
    pub(crate) fn legacy_shape(file: &'f Ppt, slide: usize, index: usize, kind: Kind) -> Self {
        Self::element_node(
            file,
            &[PathStep::at(Kind::Slide.name(), Position::new(slide))],
            PathStep::at(Kind::Shape.name(), Position::new(index)),
            Element::Legacy(super::legacy::Text::shape(slide, index, kind)),
        )
    }

    pub(crate) fn shape_node(
        file: &'f Ppt,
        parent_steps: &[PathStep<'static>],
        slide: usize,
        kind: Kind,
        ordinal: usize,
        source: Arc<[ShapeEnum<'static>]>,
        path: Arc<[usize]>,
    ) -> Self {
        Self {
            file,
            item: Item::Shape(ShapeItem {
                slide,
                kind,
                source,
                path,
            }),
            steps: child_steps(
                parent_steps,
                PathStep::at(kind.name(), Position::new(ordinal)),
            ),
        }
    }

    /// Construct a slide's notes node.
    pub(crate) fn notes_node(file: &'f Ppt, slide: usize, text: Arc<str>) -> Self {
        Self {
            file,
            item: Item::Notes(NotesItem { slide, text }),
            steps: Arc::from(
                vec![
                    PathStep::at("slide", Position::new(slide)),
                    PathStep::new("notes"),
                ]
                .into_boxed_slice(),
            ),
        }
    }

    /// Construct the paragraph at `index` of the text shape at `shape_steps`.
    pub(crate) fn paragraph_at(
        file: &'f Ppt,
        shape_steps: &[PathStep<'static>],
        shape: ShapeItem,
        cell: Option<Arc<CellText>>,
        index: usize,
        bytes: std::ops::Range<usize>,
    ) -> Self {
        Self {
            file,
            item: Item::Paragraph(ParagraphItem {
                shape,
                cell,
                index,
                bytes,
            }),
            steps: child_steps(shape_steps, PathStep::at("paragraph", Position::new(index))),
        }
    }

    /// Construct an element node under `parent_steps`.
    pub(crate) fn element_node(
        file: &'f Ppt,
        parent_steps: &[PathStep<'static>],
        step: PathStep<'static>,
        element: Element,
    ) -> Self {
        Self {
            file,
            item: Item::Element(Box::new(element)),
            steps: child_steps(parent_steps, step),
        }
    }

    /// The element carried by this node.
    pub(crate) fn element_item(&self) -> Option<&Element> {
        match &self.item {
            Item::Element(element) => Some(element),
            _ => None,
        }
    }

    pub(crate) fn file(&self) -> &'f Ppt {
        self.file
    }

    pub(crate) fn item(&self) -> &Item {
        &self.item
    }

    pub(crate) fn steps(&self) -> &[PathStep<'static>] {
        &self.steps
    }

    /// The zero-based slide position containing this node.
    #[must_use]
    pub fn slide(&self) -> Option<Position> {
        self.slide_position().map(Position::new)
    }

    pub(crate) fn slide_position(&self) -> Option<usize> {
        match &self.item {
            Item::Presentation => None,
            Item::Slide(slide) => Some(slide.position),
            Item::Shape(shape) => Some(shape.slide),
            Item::Notes(notes) => Some(notes.slide),
            Item::Paragraph(paragraph) => Some(paragraph.shape.slide),
            Item::Element(element) => element.slide(),
        }
    }

    /// Return the native source-order target for a direct slide shape.
    ///
    /// The native PPT edit owner addresses a shape by its index in the
    /// complete slide shape array.  A navigation path's final ordinal is
    /// kind-specific (`/shape[N]`, `/picture[N]`, ...), so it cannot be used
    /// as the native target.  Nested group paths are deliberately refused by
    /// returning `None` until the native transaction grows a group-aware
    /// target identity.
    pub(crate) fn native_shape_target(&self) -> Option<litchi_ppt::text_edit::Target> {
        if let Some(Element::Chart { slide, chart }) = self.element_item() {
            return Some(litchi_ppt::text_edit::Target::new(
                Position::new(*slide),
                Position::new(chart.frame_index?),
            ));
        }
        let shape = self.shape_item()?;
        if shape.kind == Kind::Table
            && matches!(
                self.element(),
                Kind::Paragraph | Kind::Run | Kind::LineBreak | Kind::Hyperlink
            )
        {
            return None;
        }
        let [position] = shape.path.as_ref() else {
            return None;
        };
        Some(litchi_ppt::text_edit::Target::new(
            Position::new(shape.slide),
            Position::new(*position),
        ))
    }

    /// Return the native complete anchor bounds for a shape that exposes
    /// them through the read projection.
    ///
    /// The bounds are the shape's own anchor: master units for a shape on
    /// the slide, the enclosing group's child coordinates for a group
    /// member. [`Self::placed_bound`] reports them on the slide.
    pub(crate) fn anchor_bounds(&self) -> Option<(i32, i32, i32, i32)> {
        if let Some(Element::Chart { chart, .. }) = self.element_item() {
            return chart.bounds;
        }
        match self.shape()? {
            ShapeEnum::TextBox(shape) => {
                let properties = shape.properties();
                Some((
                    properties.x,
                    properties.y,
                    properties.width,
                    properties.height,
                ))
            },
            ShapeEnum::Placeholder(shape) => {
                let properties = shape.properties();
                Some((
                    properties.x,
                    properties.y,
                    properties.width,
                    properties.height,
                ))
            },
            ShapeEnum::AutoShape(shape) => {
                let properties = shape.properties();
                Some((
                    properties.x,
                    properties.y,
                    properties.width,
                    properties.height,
                ))
            },
            ShapeEnum::Picture(shape) => {
                let properties = shape.properties();
                Some((
                    properties.x,
                    properties.y,
                    properties.width,
                    properties.height,
                ))
            },
            ShapeEnum::Table(shape) => {
                Some((shape.left(), shape.top(), shape.width(), shape.height()))
            },
            ShapeEnum::Group(shape) => {
                Some((shape.left(), shape.top(), shape.width(), shape.height()))
            },
            ShapeEnum::Line(line) => line_bounds(line),
        }
    }

    /// One axis (`0` x, `1` y, `2` width, `3` height) of the shape's anchor
    /// bounds in slide coordinates: a group member's child anchor mapped
    /// through every enclosing group (see [`GroupSpace`]).
    pub(crate) fn placed_bound(&self, axis: usize) -> Option<Value<'static>> {
        let bounds = self.anchor_bounds()?;
        let space = self.shape_item().map_or(GroupSpace::IDENTITY, |shape| {
            enclosing_space(&shape.source, &shape.path)
        });
        Some(placed(space, bounds, axis))
    }

    /// The native shape carried by a shape node.
    #[must_use]
    pub fn shape(&self) -> Option<&ShapeEnum<'static>> {
        match &self.item {
            Item::Shape(shape) => resolve_shape(&shape.source, &shape.path),
            Item::Paragraph(paragraph) => {
                resolve_shape(&paragraph.shape.source, &paragraph.shape.path)
            },
            Item::Element(element) => element
                .shape_item()
                .and_then(|shape| resolve_shape(&shape.source, &shape.path)),
            Item::Presentation | Item::Slide(_) | Item::Notes(_) => None,
        }
    }

    /// The shape item behind a shape node, or the shape a paragraph belongs to.
    pub(crate) fn shape_item(&self) -> Option<&ShapeItem> {
        match &self.item {
            Item::Shape(shape) => Some(shape),
            Item::Paragraph(paragraph) => Some(&paragraph.shape),
            Item::Element(element) => element.shape_item(),
            Item::Presentation | Item::Slide(_) | Item::Notes(_) => None,
        }
    }

    pub(crate) fn paragraph_source(&self) -> Result<ParagraphSource> {
        let body = super::elements::shape_runs(self).map_err(super::write::text_edit_error)?;
        let display = if body.is_none() {
            self.shape()
                .ok_or_else(vanished)?
                .text()
                .map_err(Error::from)?
        } else {
            String::new()
        };
        Ok(ParagraphSource { body, display })
    }

    /// The zero-based paragraph index of a paragraph node.
    pub(crate) fn paragraph_index(&self) -> Option<usize> {
        match &self.item {
            Item::Paragraph(paragraph) => Some(paragraph.index),
            _ => None,
        }
    }

    /// The shape name (`wzName`), or a picture's file name when it has none.
    #[must_use]
    pub fn shape_name(&self) -> Option<&str> {
        if let Some(Element::Legacy(text)) = self.element_item()
            && matches!(text.kind, Kind::Shape | Kind::Placeholder)
        {
            return text.source(self.file)?.placeholder_name();
        }
        self.shape().and_then(shape_name)
    }

    /// The physical element kind used by navigation and query matching.
    pub(crate) fn element(&self) -> Kind {
        match &self.item {
            Item::Presentation => Kind::Presentation,
            Item::Slide(_) => Kind::Slide,
            Item::Shape(shape) => shape.kind,
            Item::Notes(_) => Kind::Notes,
            Item::Paragraph(_) => Kind::Paragraph,
            Item::Element(element) => element.kind(),
        }
    }

    /// The semantic kind used by query inspection.  Placeholders retain
    /// their physical shape node and path, but are a distinct query subject.
    pub(crate) fn semantic_kind(&self) -> Kind {
        match (&self.item, self.shape()) {
            (Item::Shape(_), Some(ShapeEnum::Placeholder(_))) => Kind::Placeholder,
            _ => self.element(),
        }
    }

    /// The property table kind.  A placeholder remains physically a shape in
    /// the native tree, but has its own semantic properties.
    pub(crate) fn property_kind(&self) -> Kind {
        self.semantic_kind()
    }

    /// The OfficeCLI semantic type name.
    pub(crate) fn type_name(&self) -> &'static str {
        self.element_kind().as_str()
    }

    /// The unified element kind: the OfficeCLI type.
    pub(crate) fn element_kind(&self) -> ElementKind {
        match (&self.item, self.shape()) {
            (Item::Shape(_), Some(ShapeEnum::Placeholder(placeholder)))
                if placeholder.is_title() =>
            {
                ElementKind::Title
            },
            (Item::Shape(_), Some(ShapeEnum::Placeholder(_))) => ElementKind::Placeholder,
            (Item::Element(element), _)
                if let Element::Legacy(text) = &**element
                    && text.kind == Kind::Placeholder
                    && text
                        .source(self.file)
                        .is_some_and(|s| s.role() == litchi_ppt::powerpoint95::TextRole::Title) =>
            {
                ElementKind::Title
            },
            _ => self.element().element_kind(),
        }
    }

    /// The node's text member.  Legacy PPT exposes aggregate text for text
    /// shapes, including the native aggregate table/group text where the
    /// leaf provides it.
    pub(crate) fn text_member(&self) -> Result<Option<Cow<'_, str>>> {
        match &self.item {
            Item::Slide(slide) if let Some(legacy) = self.file.powerpoint95() => Ok(legacy
                .slides()
                .get(slide.position)
                .map(|s| Cow::Owned(s.text()))),
            Item::Notes(notes) => Ok(Some(Cow::Borrowed(&notes.text))),
            Item::Paragraph(paragraph) => {
                let text = paragraph
                    .cell
                    .as_ref()
                    .map(|cell| cell.body.text())
                    .or_else(|| self.shape().and_then(ShapeEnum::paragraph_text))
                    .and_then(|text| text.get(paragraph.bytes.clone()))
                    .ok_or_else(vanished)?;
                Ok(Some(Cow::Borrowed(text)))
            },
            Item::Element(element) => element.text(self),
            _ => match self.shape() {
                Some(shape)
                    if matches!(self.element(), Kind::Shape | Kind::Table | Kind::Group) =>
                {
                    shape
                        .text()
                        .map(|text| Some(Cow::Owned(text)))
                        .map_err(Error::from)
                },
                _ => Ok(None),
            },
        }
    }

    fn preview_member(&self) -> Result<Option<Preview<'_>>> {
        match &self.item {
            Item::Presentation => Ok(None),
            Item::Slide(slide) => Ok(Some(Preview::Text(Cow::Owned(slide_title(
                self.file,
                slide.position,
            )?)))),
            Item::Shape(shape) => shape_preview(shape),
            Item::Notes(notes) => Ok(Some(Preview::Prefix(Cow::Borrowed(&notes.text)))),
            Item::Paragraph(_) => Ok(self.text_member()?.map(Preview::Prefix)),
            Item::Element(element) => element.preview(self),
        }
    }

    fn child_count_member(&self) -> Result<Option<u32>> {
        let count = match &self.item {
            Item::Presentation => self.file.slide_count()?,
            Item::Slide(slide) if let Some(legacy) = self.file.powerpoint95() => legacy
                .slides()
                .get(slide.position)
                .ok_or_else(|| missing_slide(slide.position))?
                .texts()
                .len(),
            Item::Slide(slide) => self
                .file
                .reader()?
                .slide_at(slide.position)?
                .ok_or_else(|| missing_slide(slide.position))?
                .shape_count()?,
            Item::Shape(shape) => match resolve_shape(&shape.source, &shape.path) {
                Some(ShapeEnum::Group(group)) => group.children().len(),
                Some(native) => paragraph_count(native),
                None => 0,
            },
            Item::Notes(_) | Item::Paragraph(_) => 0,
            Item::Element(element) => element.child_count(self)?,
        };
        Ok(Some(u32::try_from(count).unwrap_or(u32::MAX)))
    }

    pub(crate) fn format_member(&self) -> Result<Format<'_>> {
        self.project_values(None)
    }

    /// Include implicit Boolean and baseline defaults when testing assignments.
    pub(super) fn project_values(
        &self,
        assignments: Option<&crate::Props<'_>>,
    ) -> Result<Format<'_>> {
        let props = Props::new(self, assignments.is_some())?;
        let table = match (self.property_kind(), assignments) {
            (Kind::Presentation, Some(keys)) => super::metadata::comparison_keys(keys),
            (kind, _) => kind.spec().props,
        };
        Ok(Format::new(table, Source::Ppt(props)))
    }
}

impl<'f> Project<'f> for Node<'f> {
    fn kind(&self) -> ElementKind {
        self.element_kind()
    }

    fn file_format(&self) -> FileFormat {
        FileFormat::Ppt
    }

    fn path(&self) -> NodePath<'_> {
        NodePath::new(self.steps())
    }

    fn positional_path(&self) -> NodePath<'_> {
        NodePath::new(self.steps())
    }

    fn text(&self) -> Result<Option<Cow<'_, str>>> {
        self.file.check_source()?;
        let result = self.text_member();
        self.file.check_source().and(result)
    }

    fn preview(&self) -> Result<Option<Preview<'_>>> {
        self.file.check_source()?;
        let result = self.preview_member();
        self.file.check_source().and(result)
    }

    fn child_count(&self, _: &ViewOptions) -> Result<Option<u32>> {
        self.file.check_source()?;
        let result = self.child_count_member();
        self.file.check_source().and(result)
    }

    fn format(&self) -> Result<Format<'_>> {
        self.file.check_source()?;
        let result = self.format_member();
        self.file.check_source().and(result)
    }

    fn children(&self, _: &ViewOptions) -> ViewChildren<'_, 'f> {
        ViewChildren::ppt(Children::of(self, KindSet::ALL))
    }
}

impl fmt::Debug for Node<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter
            .debug_struct("Node")
            .field("type", &self.type_name())
            .field("slide", &self.slide())
            .finish_non_exhaustive()
    }
}

/// The values behind one node's `format` projection.
pub(crate) struct Props<'a> {
    kind: PropKind<'a>,
}

enum PropKind<'a> {
    Root {
        file: &'a Ppt,
        properties: Vec<(&'static str, Value<'static>)>,
        slide_count: usize,
        size: Option<litchi_ppt::DocumentDimensions>,
    },
    /// Notes, whose only property is their text.
    Text(Cow<'a, str>),
    /// A paragraph, whose text is its node text, not a property.
    Paragraph(visual::ParagraphStyle),
    LegacySlide(&'a litchi_ppt::powerpoint95::Slide),
    Slide {
        number: usize,
        slide_id: u32,
        persist_id: u32,
        layout: Option<litchi_ppt::slide_order::SlideLayout>,
        timing: Option<litchi_ppt::ParsedSlideTiming>,
        name: Option<String>,
        reader: &'a litchi_ppt::Presentation,
        background: std::sync::OnceLock<Option<Box<litchi_ppt::slide_order::BackgroundEdit>>>,
        title: Option<String>,
        transition: Option<&'static str>,
        speed: Option<&'static str>,
        notes: Option<Arc<str>>,
    },
    Shape {
        kind: Kind,
        shape: &'a ShapeEnum<'static>,
        /// The map from the shape's anchor coordinates to the slide's.
        space: GroupSpace,
        style: visual::ShapeStyle,
        paragraph: Box<visual::ParagraphStyle>,
        click: Option<Box<litchi_ppt::hyperlink::Click>>,
    },
    /// An element's values, in its table's order.
    Element(Values<'a>),
}

impl<'a> Props<'a> {
    fn new(node: &'a Node<'_>, include_defaults: bool) -> Result<Self> {
        let kind = match &node.item {
            Item::Presentation => PropKind::Root {
                file: node.file,
                properties: super::metadata::root_values(node.file)?,
                slide_count: node.file.slide_count()?,
                size: node.file.slide_dimensions()?,
            },
            Item::Slide(slide) if let Some(legacy) = node.file.powerpoint95() => {
                PropKind::LegacySlide(
                    legacy
                        .slides()
                        .get(slide.position)
                        .ok_or_else(|| missing_slide(slide.position))?,
                )
            },
            Item::Slide(slide) => {
                let selected = node
                    .file
                    .reader()?
                    .slide_at(slide.position)?
                    .ok_or_else(|| missing_slide(slide.position))?;
                let effect = selected.transition()?;
                PropKind::Slide {
                    number: selected.slide_number(),
                    slide_id: selected.slide_id(),
                    persist_id: selected.persist_id(),
                    layout: selected.layout(),
                    // An optional title must never make other slide properties
                    // depend on successful decoding of the entire shape tree.
                    title: selected
                        .title_placeholder()
                        .ok()
                        .flatten()
                        .and_then(|(_, shape)| match shape {
                            ShapeEnum::Placeholder(p) => Some(p.untrimmed_text().to_owned()),
                            _ => None,
                        }),
                    timing: selected.timing(),
                    name: selected.name(),
                    reader: node.file.reader()?,
                    background: Default::default(),
                    transition: effect
                        .as_ref()
                        .filter(|t| t.has_effect())
                        .map(|t| transition(t.transition_type)),
                    speed: effect.map(|t| match t.speed {
                        litchi_ppt::TransitionSpeed::Slow => "slow",
                        litchi_ppt::TransitionSpeed::Medium => "medium",
                        litchi_ppt::TransitionSpeed::Fast => "fast",
                    }),
                    notes: super::nav::slide_notes(node.file, slide.position)?,
                }
            },
            Item::Shape(item) => {
                let shape = resolve_shape(&item.source, &item.path).ok_or_else(vanished)?;
                let slide = node
                    .file
                    .reader()?
                    .slide_at(item.slide)?
                    .ok_or_else(|| missing_slide(item.slide))?;
                let kind = node.property_kind();
                let paragraph = if matches!(kind, Kind::Shape | Kind::Placeholder) {
                    visual::ParagraphStyle::read(
                        &slide,
                        Some(shape),
                        shape.id(),
                        None,
                        node.file,
                        include_defaults,
                    )?
                } else {
                    Default::default()
                };
                let space = enclosing_space(&item.source, &item.path);
                PropKind::Shape {
                    kind,
                    shape,
                    space,
                    style: if matches!(
                        kind,
                        Kind::Picture
                            | Kind::Shape
                            | Kind::Placeholder
                            | Kind::Connector
                            | Kind::Group
                    ) {
                        let mut style =
                            node.file
                                .0
                                .styles
                                .read(&slide, shape.id(), node.file.reader()?)?;
                        if item.path.len() > 1
                            && let Some(map) = litchi_ppt::shapes::GroupTransform::enclosing(
                                &item.source,
                                &item.path[..item.path.len() - 1],
                            )
                        {
                            style.place_member(map, node.anchor_bounds());
                        }
                        if kind == Kind::Connector {
                            style.connections(&slide, shape.id());
                        }
                        style
                    } else {
                        Default::default()
                    },
                    paragraph: Box::new(paragraph),
                    click: if matches!(
                        kind,
                        Kind::Shape | Kind::Placeholder | Kind::Picture | Kind::Group
                    ) {
                        super::elements::shape_click(node)?.map(Box::new)
                    } else {
                        None
                    },
                }
            },
            Item::Notes(_) => PropKind::Text(node.text_member()?.ok_or_else(vanished)?),
            Item::Paragraph(item) => {
                let slide = node
                    .file
                    .reader()?
                    .slide_at(item.shape.slide)?
                    .ok_or_else(|| missing_slide(item.shape.slide))?;
                PropKind::Paragraph(visual::ParagraphStyle::read(
                    &slide,
                    node.shape().filter(|_| item.cell.is_none()),
                    item.cell
                        .as_ref()
                        .map(|cell| cell.id)
                        .or_else(|| node.shape().map(ShapeEnum::id))
                        .ok_or_else(vanished)?,
                    Some(item.index),
                    node.file,
                    include_defaults,
                )?)
            },
            Item::Element(element) => PropKind::Element(element.values(node, include_defaults)?),
        };
        Ok(Self { kind })
    }

    /// Read one property by its static table index.
    pub(crate) fn get(&self, index: usize) -> Option<Value<'a>> {
        match &self.kind {
            PropKind::LegacySlide(slide) => match Kind::Slide.spec().props.get(index)?.name {
                "slideNumber" => Some(count(slide.number())),
                "title" => slide.title().map(|title| Value::Text(Cow::Borrowed(title))),
                "notes" => slide
                    .notes_text()
                    .map(|notes| Value::Text(Cow::Owned(notes))),
                _ => None,
            },
            PropKind::Root { file, .. } if index >= super::spec::ROOT_THEME_START => {
                file.theme_property(index - super::spec::ROOT_THEME_START)
            },
            PropKind::Root {
                slide_count,
                size,
                properties,
                ..
            } => match Kind::Presentation.spec().props.get(index)?.name {
                "slideWidth" => size.map(|s| length(s.width)),
                "slideHeight" => size.map(|s| length(s.height)),
                "slideCount" => Some(Value::Int(i64::try_from(*slide_count).unwrap_or(i64::MAX))),
                key => properties
                    .iter()
                    .find(|(k, _)| *k == key)
                    .map(|(_, v)| v.clone()),
            },
            PropKind::Slide {
                number,
                slide_id,
                persist_id,
                layout,
                timing,
                name,
                reader,
                background,
                title,
                transition,
                speed,
                notes,
            } => {
                match Kind::Slide.spec().props.get(index)?.name {
                    "name" => name.clone().map(|s| Value::Text(Cow::Owned(s))),
                    "title" => title.as_ref().map(|s| Value::Text(Cow::Owned(s.clone()))),
                    key @ ("background" | "background.mode" | "background.alpha") => {
                        super::styles::background::value(
                            background
                                .get_or_init(|| reader.local_background(*persist_id).map(Box::new))
                                .as_deref()?,
                            key,
                        )
                    },
                    "transitionSpeed" => speed.map(Value::Token),
                    "notes" => notes
                        .as_ref()
                        .map(|s| Value::Text(Cow::Owned(s.to_string()))),
                    "transition" => transition.map(|s| Value::Text(Cow::Borrowed(s))),
                    "slideNumber" => Some(Value::Int(i64::try_from(*number).unwrap_or(i64::MAX))),
                    "slideId" => Some(Value::Int(i64::from(*slide_id))),
                    "persistId" => Some(Value::Int(i64::from(*persist_id))),
                    "layout" => layout
                        .map(|l| Value::Text(Cow::Borrowed(super::layout::names(l.geometry).0))),
                    "layoutType" => layout
                        .map(|l| Value::Text(Cow::Borrowed(super::layout::names(l.geometry).1))),
                    "masterId" => layout
                        .filter(|l| l.master_id != 0)
                        .map(|l| Value::Int(i64::from(l.master_id))),
                    "hidden" => timing.as_ref().map(|value| Value::Bool(value.hidden)),
                    "advanceClick" => timing
                        .as_ref()
                        .map(|value| Value::Bool(value.advance_on_click)),
                    "advanceTime" => timing
                        .as_ref()
                        .filter(|value| value.auto_advance)
                        .map(|value| Value::Int(i64::from(value.advance_time_ms))),
                    _ => None,
                }
            },
            PropKind::Shape {
                kind,
                shape,
                space,
                style,
                paragraph,
                click,
            } => {
                let key = kind.spec().props.get(index)?.name;
                if super::spec::is_link_key(key) {
                    return super::elements::link_value(click.as_deref(), key);
                }
                if let Some(name) = key.strip_prefix("effective.") {
                    return paragraph.effective(name);
                }
                if *kind == Kind::Connector && key == "color" {
                    return style.value("line");
                }
                if matches!(kind, Kind::Shape | Kind::Placeholder)
                    && super::spec::is_character_key(key)
                {
                    paragraph.value(key)
                } else {
                    style
                        .value(key)
                        .or_else(|| shape_value(*kind, shape, *space, index))
                }
            },
            PropKind::Text(text) => (index == 0).then(|| Value::Text(text.clone())),
            PropKind::Paragraph(style) => {
                style.value(Kind::Paragraph.spec().props.get(index)?.name)
            },
            PropKind::Element(values) => values.get(index),
        }
    }
}

pub(crate) fn paragraphs(text: &str) -> impl Iterator<Item = &str> {
    litchi_ppt::text_edit::paragraphs(text).map(|(part, _)| part)
}

/// The native atom determines paragraph boundaries. The aggregate shape
/// text records how the producer presented its outer whitespace and is the
/// read fallback for a shape with no unique text atom.
pub(crate) struct ParagraphSource {
    body: Option<Arc<litchi_ppt::text_edit::TextRuns>>,
    display: String,
}

impl ParagraphSource {
    pub(crate) fn original(&self) -> &str {
        self.body.as_ref().map_or(&self.display, |body| body.text())
    }

    pub(crate) fn replacement_source(&self) -> Option<&str> {
        // With no existing text, the native writer can create the first
        // textbox after checking ownership. Never rebuild nonempty content
        // from a potentially trimmed aggregate.
        match &self.body {
            Some(body) => Some(body.text()),
            None if self.display.is_empty() => Some(""),
            None => None,
        }
    }
}

/// Byte bounds into the shape-owned text. The enumeration cursor advances
/// over one mark at a time, including a leading or consecutive empty slot.
pub(crate) fn paragraph_bytes(text: &str, start: usize) -> Option<std::ops::Range<usize>> {
    let rest = text.get(start..)?;
    Some(start..start + rest.find('\r').unwrap_or(rest.len()))
}

pub(crate) fn paragraph_count(shape: &ShapeEnum<'static>) -> usize {
    shape.paragraph_text().map_or(0, |s| s.split('\r').count())
}

pub(crate) fn has_text_body(shape: &ShapeEnum<'static>) -> bool {
    shape.paragraph_text().is_some()
}

pub(super) fn vanished() -> Error {
    Error::new(Code::InternalError, "shape vanished from the native scene")
        .with_format(FileFormat::Ppt)
}

/// A shape property; `space` maps the shape's anchor coordinates to the
/// slide's.
fn shape_value<'a>(
    kind: Kind,
    shape: &'a ShapeEnum<'static>,
    space: GroupSpace,
    index: usize,
) -> Option<Value<'a>> {
    let key = kind.spec().props.get(index)?.name;
    if matches!(key, "name" | "alt" | "sourceIndex" | "zorder") {
        return identity_value(shape, key);
    }
    match kind {
        Kind::Placeholder => placeholder_value(shape, space, key),
        Kind::Picture => picture_value(shape, space, key),
        Kind::Table => table_value(shape, space, key),
        Kind::Group => group_value(shape, space, key),
        Kind::Connector => connector_value(shape, space, key),
        Kind::Shape => generic_shape_value(shape, space, key),
        _ => None,
    }
}

/// The axis (`0` x, `1` y, `2` width, `3` height) a geometry key names.
fn axis(key: &str) -> Option<usize> {
    match key {
        "x" => Some(0),
        "y" => Some(1),
        "width" => Some(2),
        "height" => Some(3),
        _ => None,
    }
}

/// The anchor box of a shape's common properties.
fn property_box(properties: &ShapeProperties) -> (i32, i32, i32, i32) {
    (
        properties.x,
        properties.y,
        properties.width,
        properties.height,
    )
}

/// One axis of a native anchor box (master units in the shape's anchor
/// coordinates) as a length in slide coordinates.
pub(crate) fn placed(
    space: GroupSpace,
    (x, y, width, height): (i32, i32, i32, i32),
    axis: usize,
) -> Value<'static> {
    let raw = [x, y, width, height];
    let axis = axis.min(3);
    if space.is_identity() {
        return length(raw[axis]);
    }
    let mapped = space.map_box(raw.map(i64::from))[axis];
    // One master unit (1/576 inch) is 3175/2 EMUs.
    Value::Length(Length::from_emu(group_space::round(mapped * 1587.5)))
}

/// The map from the anchor coordinates of the shape whose `spid` is `id`
/// to the slide's; the identity when no shape of `source` has that id.
pub(crate) fn shape_id_space(source: &[ShapeEnum<'static>], id: u32) -> GroupSpace {
    // Depth-first over the shape tree, keeping the index trail of each
    // pending shape; the reader bounds the tree's depth.
    let mut pending: Vec<Vec<usize>> = (0..source.len()).rev().map(|index| vec![index]).collect();
    while let Some(path) = pending.pop() {
        let Some(shape) = resolve_shape(source, &path) else {
            continue;
        };
        if shape.id() == id {
            return enclosing_space(source, &path);
        }
        if let Some(group) = shape.as_group() {
            for index in (0..group.children().len()).rev() {
                let mut child = path.clone();
                child.push(index);
                pending.push(child);
            }
        }
    }
    GroupSpace::IDENTITY
}

/// The map from the anchor coordinates of the shape at `path` to the
/// slide's: each enclosing group's child space ([MS-ODRAW] 2.2.38) mapped
/// onto that group's anchor, composed from the innermost group out.
fn enclosing_space(source: &[ShapeEnum<'static>], path: &[usize]) -> GroupSpace {
    let Some((_, ancestors)) = path.split_last() else {
        return GroupSpace::IDENTITY;
    };
    let mut space = GroupSpace::IDENTITY;
    let mut level = source;
    for &index in ancestors {
        let Some(group) = level.get(index).and_then(ShapeEnum::as_group) else {
            break;
        };
        // A group without a child rectangle keeps its members' anchors as
        // they are, as before the space was known.
        if let Some(child) = group.child_bounds() {
            let inner = GroupSpace::of_group(
                [group.left(), group.top(), group.width(), group.height()].map(i64::from),
                [
                    i64::from(child.left),
                    i64::from(child.top),
                    i64::from(child.right) - i64::from(child.left),
                    i64::from(child.bottom) - i64::from(child.top),
                ],
            );
            space = inner.then(space);
        }
        level = group.children();
    }
    space
}

/// The identity properties every shape kind shares: the `wzName` name, the
/// `wzDescription` alternative text and the stable source index.
fn identity_value<'a>(shape: &'a ShapeEnum<'static>, key: &str) -> Option<Value<'a>> {
    match key {
        "name" => shape_name(shape).map(|name| Value::Text(Cow::Borrowed(name))),
        "alt" => shape
            .description()
            .map(|alt| Value::Text(Cow::Borrowed(alt))),
        "sourceIndex" => shape.source_index().map(count),
        "zorder" => shape.source_index().map(|i| count(i + 1)),
        _ => None,
    }
}

fn generic_shape_value<'a>(
    shape: &'a ShapeEnum<'static>,
    space: GroupSpace,
    key: &str,
) -> Option<Value<'a>> {
    if let Some(axis) = axis(key) {
        let bounds = match shape {
            ShapeEnum::Line(line) => line_bounds(line)?,
            _ => property_box(common_properties(shape)?),
        };
        return Some(placed(space, bounds, axis));
    }
    match key {
        "id" => shape_id(shape).map(|id| Value::Int(i64::from(id))),
        "shapeType" => Some(Value::Text(Cow::Owned(shape.shape_type().to_string()))),
        "rotation" => {
            common_properties(shape).map(|props| Value::Number(f64::from(props.rotation)))
        },
        "hidden" => common_properties(shape).map(|props| Value::Bool(props.hidden)),
        _ => None,
    }
}

fn placeholder_value<'a>(
    shape: &'a ShapeEnum<'static>,
    space: GroupSpace,
    key: &str,
) -> Option<Value<'a>> {
    let ShapeEnum::Placeholder(placeholder) = shape else {
        return None;
    };
    if let Some(axis) = axis(key) {
        return Some(placed(space, property_box(placeholder.properties()), axis));
    }
    match key {
        "id" => Some(Value::Int(i64::from(placeholder.properties().id))),
        "placeholderType" => Some(Value::Text(Cow::Owned(
            placeholder.placeholder_type().to_string(),
        ))),
        "placeholderIndex" => placeholder
            .index()
            .map(|index| Value::Int(i64::from(index))),
        "rotation" => Some(Value::Number(f64::from(placeholder.properties().rotation))),
        "hidden" => Some(Value::Bool(placeholder.properties().hidden)),
        _ => None,
    }
}

fn picture_value<'a>(
    shape: &'a ShapeEnum<'static>,
    space: GroupSpace,
    key: &str,
) -> Option<Value<'a>> {
    let ShapeEnum::Picture(picture) = shape else {
        return None;
    };
    if let Some(axis) = axis(key) {
        return Some(placed(space, property_box(picture.properties()), axis));
    }
    match key {
        "id" => Some(Value::Int(i64::from(picture.properties().id))),
        "frameKind" => Some(Value::Text(Cow::Borrowed(match picture.frame_kind() {
            PictureFrameKind::Picture => "Picture",
            PictureFrameKind::OleObject => "OleObject",
            PictureFrameKind::Media => "Media",
        }))),
        "rotation" => Some(Value::Number(f64::from(picture.properties().rotation))),
        "hidden" => Some(Value::Bool(picture.properties().hidden)),
        _ => None,
    }
}

fn table_value<'a>(
    shape: &'a ShapeEnum<'static>,
    space: GroupSpace,
    key: &str,
) -> Option<Value<'a>> {
    let table = shape.as_table()?;
    if let Some(axis) = axis(key) {
        let bounds = (table.left(), table.top(), table.width(), table.height());
        return Some(placed(space, bounds, axis));
    }
    match key {
        "id" => Some(Value::Int(i64::from(table.id()))),
        "rows" => Some(count(table.rows())),
        "columns" => Some(count(table.columns())),
        _ => None,
    }
}

fn group_value<'a>(
    shape: &'a ShapeEnum<'static>,
    space: GroupSpace,
    key: &str,
) -> Option<Value<'a>> {
    let group = shape.as_group()?;
    if let Some(axis) = axis(key) {
        let bounds = (group.left(), group.top(), group.width(), group.height());
        return Some(placed(space, bounds, axis));
    }
    match key {
        "id" => Some(Value::Int(i64::from(group.id()))),
        _ => None,
    }
}

fn line_bounds(line: &litchi_ppt::shapes::shape_enum::LineShape) -> Option<(i32, i32, i32, i32)> {
    let (x1, y1, x2, y2) = line.endpoints();
    Some((x1, y1, x2.checked_sub(x1)?, y2.checked_sub(y1)?))
}

fn connector_value<'a>(
    shape: &'a ShapeEnum<'static>,
    space: GroupSpace,
    key: &str,
) -> Option<Value<'a>> {
    let line = shape.as_line()?;
    if let Some(axis) = axis(key) {
        return Some(placed(space, line_bounds(line)?, axis));
    }
    match key {
        "id" => Some(Value::Int(i64::from(line.id()))),
        "shapeType" => Some(Value::Text(Cow::Owned(line.shape_type().to_string()))),
        "length" if space.is_identity() => Some(Value::Number(line.length())),
        "length" => {
            let (x1, y1, x2, y2) = line.endpoints();
            Some(Value::Number(space.map_length(
                i64::from(x1),
                i64::from(y1),
                i64::from(x2),
                i64::from(y2),
            )))
        },
        _ => None,
    }
}

fn common_properties<'a>(shape: &'a ShapeEnum<'static>) -> Option<&'a ShapeProperties> {
    match shape {
        ShapeEnum::TextBox(shape) => Some(shape.properties()),
        ShapeEnum::Placeholder(shape) => Some(shape.properties()),
        ShapeEnum::AutoShape(shape) => Some(shape.properties()),
        ShapeEnum::Picture(shape) => Some(shape.properties()),
        ShapeEnum::Table(_) | ShapeEnum::Group(_) | ShapeEnum::Line(_) => None,
    }
}

pub(super) fn resolve_shape<'a>(
    source: &'a [ShapeEnum<'static>],
    path: &[usize],
) -> Option<&'a ShapeEnum<'static>> {
    let (&first, rest) = path.split_first()?;
    let mut shape = source.get(first)?;
    for &index in rest {
        shape = shape.as_group()?.children().get(index)?;
    }
    Some(shape)
}

fn shape_id(shape: &ShapeEnum<'static>) -> Option<u32> {
    match shape {
        ShapeEnum::TextBox(shape) => Some(shape.properties().id),
        ShapeEnum::Placeholder(shape) => Some(shape.properties().id),
        ShapeEnum::AutoShape(shape) => Some(shape.properties().id),
        ShapeEnum::Picture(shape) => Some(shape.properties().id),
        ShapeEnum::Table(shape) => Some(shape.id()),
        ShapeEnum::Group(shape) => Some(shape.id()),
        ShapeEnum::Line(shape) => Some(shape.id()),
    }
}

/// The shape name (`wzName`); a picture without one falls back to the
/// file name its frame was authored with.
pub(crate) fn shape_name<'a>(shape: &'a ShapeEnum<'static>) -> Option<&'a str> {
    match shape {
        ShapeEnum::Picture(picture) => shape.name().or_else(|| picture.name()),
        _ => shape.name(),
    }
}

pub(crate) fn length(master: i32) -> Value<'static> {
    // Native PPT anchors use 1/576 inch; one master unit is 3175/2 EMUs.
    Value::Length(Length::from_emu(i64::from(master) * 3175 / 2))
}

/// The text of a value, as `get` shows it. One shared copy.
#[inline(never)]
pub(crate) fn shown(value: Value<'static>) -> String {
    value.to_string()
}

pub(crate) fn count(value: usize) -> Value<'static> {
    Value::Int(i64::try_from(value).unwrap_or(i64::MAX))
}

fn shape_preview<'a>(shape: &'a ShapeItem) -> Result<Option<Preview<'a>>> {
    let native = resolve_shape(&shape.source, &shape.path).ok_or_else(|| {
        Error::new(Code::InternalError, "shape vanished from the native scene")
            .with_format(FileFormat::Ppt)
    })?;
    match native {
        ShapeEnum::TextBox(_) | ShapeEnum::Placeholder(_) | ShapeEnum::AutoShape(_) => {
            let text = native.text().map_err(Error::from)?;
            if text.is_empty() {
                Ok(Some(Preview::Text(Cow::Borrowed("Shape"))))
            } else {
                // The text is owned by the native shape, so this temporary
                // allocation is retained by the preview value.
                Ok(Some(Preview::Prefix(Cow::Owned(text))))
            }
        },
        ShapeEnum::Picture(picture) => Ok(Some(Preview::Text(Cow::Owned(
            picture
                .name()
                .unwrap_or(match picture.frame_kind() {
                    PictureFrameKind::Picture => "Picture",
                    PictureFrameKind::OleObject => "OLE",
                    PictureFrameKind::Media => "Media",
                })
                .to_owned(),
        )))),
        ShapeEnum::Table(table) => Ok(Some(Preview::Text(Cow::Owned(format!(
            "Table ({}x{})",
            table.rows(),
            table.columns()
        ))))),
        ShapeEnum::Group(_) => Ok(Some(Preview::Text(Cow::Borrowed("Group")))),
        ShapeEnum::Line(line) => Ok(Some(Preview::Text(Cow::Borrowed(
            match line.shape_type() {
                litchi_ppt::shapes::ShapeType::Connector => "Connector",
                _ => "Line",
            },
        )))),
    }
}

fn slide_title(file: &Ppt, position: usize) -> Result<String> {
    if let Some(legacy) = file.powerpoint95() {
        return Ok(legacy
            .slides()
            .get(position)
            .ok_or_else(|| missing_slide(position))?
            .title()
            .unwrap_or(UNTITLED)
            .to_owned());
    }
    let slide = file
        .reader()?
        .slide_at(position)?
        .ok_or_else(|| missing_slide(position))?;
    for shape in slide.shapes()? {
        if let ShapeEnum::Placeholder(placeholder) = shape
            && placeholder.is_title()
        {
            let text = shape.text().map_err(Error::from)?;
            if !text.is_empty() {
                return Ok(text);
            }
        }
    }
    Ok(UNTITLED.to_owned())
}

fn missing_slide(position: usize) -> Error {
    Error::new(
        Code::InternalError,
        format!("slide {} vanished from the catalog", position + 1),
    )
    .with_format(FileFormat::Ppt)
}

impl fmt::Debug for Props<'_> {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str("Props { .. }")
    }
}

//! Scene changes and their checked byte-splice plans.

mod click;
mod connector;
pub use connector::Connector;
mod formatting;
pub(super) mod frame;
pub use frame::PictureSource;
mod merge;
mod page;
mod placeholders;
pub use page::{PageSettings, SlideContent};
mod table;
use formatting::{Formats, fresh_style_name};

use std::collections::BTreeMap;
use std::ops::Range;

use litchi_core::{Error, Result};
use litchi_odf_common::drawing::{GraphicAttribute, style::properties_tag};

use super::markup::{Encoded, StartTag, encode, escape_attribute, open_tag, template};
use super::styles::TextPropertyUpdate;
use super::{Object, ObjectKind, Page, Paragraph, RunKind, Scene, Story};

/// Which object list of a page an [`ObjectRef`] indexes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Scope {
    /// The slide's drawing objects.
    Page,
    /// The objects of the slide's notes page.
    Notes,
}

/// An object addressed by its page, list and position path (a top-level
/// position, then positions inside nested groups).
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct ObjectRef {
    /// Zero-based page position.
    pub page: usize,
    /// The page's object list.
    pub scope: Scope,
    /// Zero-based positions: the top-level object, then group members.
    pub path: Vec<usize>,
}

impl ObjectRef {
    /// A top-level object of a slide.
    #[must_use]
    pub fn new(page: usize, object: usize) -> Self {
        Self {
            page,
            scope: Scope::Page,
            path: vec![object],
        }
    }
}

/// The field elements [`Change::SetFieldText`] rewrites.
const TEXT_FIELDS: [&str; 16] = [
    "page-number",
    "page-count",
    "date",
    "time",
    "title",
    "subject",
    "description",
    "keywords",
    "initial-creator",
    "creator",
    "author-name",
    "creation-date",
    "creation-time",
    "modification-date",
    "modification-time",
    "file-name",
];

/// A story: an object's text, or one table cell's text.
#[derive(Debug, Clone, PartialEq, Eq, Hash)]
pub struct StoryRef {
    /// The object holding the story or the table.
    pub object: ObjectRef,
    /// A table cell as zero-based `(row, cell)` positions.
    pub cell: Option<(usize, usize)>,
}

impl StoryRef {
    /// An object's own story.
    #[must_use]
    pub fn object(object: ObjectRef) -> Self {
        Self { object, cell: None }
    }
}

/// An object attribute [`Change::SetAttribute`] writes.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Attribute {
    /// `draw:name`.
    Name,
    /// `draw:z-index`, a nonnegative integer.
    ZIndex,
    /// `svg:x`, an ODF length.
    X,
    /// `svg:y`, an ODF length.
    Y,
    /// `svg:width`, an ODF length.
    Width,
    /// `svg:height`, an ODF length.
    Height,
    /// `draw:transform` that also states the position. It replaces `svg:x`
    /// and `svg:y`, which can follow the removal of a transform.
    Transform,
    /// `draw:mirror-horizontal` of a custom shape.
    MirrorHorizontal,
    /// `draw:mirror-vertical` of a custom shape.
    MirrorVertical,
}

/// A new text box for [`Change::InsertTextBox`].
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NewTextBox {
    /// `draw:name`.
    pub name: Option<String>,
    /// `svg:x`, `svg:y`, `svg:width` and `svg:height` as ODF lengths.
    pub geometry: [String; 4],
    /// The text; `\n` separates paragraphs.
    pub text: String,
}

/// A new blank page for [`Change::InsertPage`].
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct NewPage {
    /// `draw:name`; a unique `page<N>` name when absent.
    pub name: Option<String>,
    /// The page whose drawing-page style, master page and layout the new
    /// page copies; the preceding page (or the first) when absent.
    pub like: Option<usize>,
    /// The master page for a presentation without pages to copy from.
    pub master: Option<String>,
}

/// One edit of a scene, resolved against the scene it is planned on.
///
/// Positions in one [`crate::edit::Edit::splice_scene`] call all refer to
/// the scene before the call; two changes in one call must not touch the
/// same bytes.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum Change {
    /// Publish an area fill used by a graphic style in this splice.
    #[doc(hidden)]
    AreaFill {
        fill: Option<litchi_odf_common::drawing::resources::area::Fill>,
        flat: bool,
        angles: litchi_odf_common::drawing::resources::area::Angles,
        old: Vec<(GraphicAttribute, String)>,
        picture: Option<PictureSource>,
    },
    /// Append a line or attached connector with a local drawing style.
    InsertConnector {
        /// Zero-based page.
        page: usize,
        /// Endpoints and label.
        connector: Box<Connector>,
        /// Local graphic properties.
        properties: Vec<(GraphicAttribute, String)>,
    },
    /// Edit the route or label of a connector.
    SetConnector {
        /// Existing line or connector.
        object: ObjectRef,
        /// Changes to its endpoints or label.
        connector: Box<Connector>,
    },
    /// Combine a rectangular region without discarding the covered cells' content.
    MergeCells {
        /// Upper left cell.
        target: StoryRef,
        /// Column and row counts, including the anchor.
        span: [u16; 2],
    },
    /// Change one frame's table or one cell. Widths are comma-separated ODF lengths.
    SetTableProperties {
        /// The table frame, optionally with a cell position.
        target: StoryRef,
        /// The explicit values to write.
        properties: Vec<(super::TableAttribute, String)>,
    },

    /// Replace a story with plain paragraphs (`\n` separates them), keeping
    /// the first paragraph's style and list wrappers.
    SetStoryText {
        /// The story.
        story: StoryRef,
        /// The new text.
        text: String,
    },
    /// Replace one paragraph's content with plain text.
    SetParagraphText {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// The new text; `\n` is a line break, `\t` a tab.
        text: String,
    },
    /// Write a slide annotation as a checked element splice.
    WriteComment {
        /// Slide for a new comment.
        page: usize,
        /// Existing annotation in document order, or append when absent.
        index: Option<usize>,
        /// Comment body and metadata.
        annotation: Box<crate::annotation::Annotation>,
    },
    /// Add the missing speaker notes frame of a slide.
    InsertNotes {
        /// Zero-based slide index.
        page: usize,
        /// Speaker text, one paragraph per line.
        text: String,
    },
    /// Insert an independent text span in a paragraph.
    InsertRun {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based insertion position among runs.
        index: usize,
        /// The new text.
        text: String,
    },
    /// Replace one run's content with plain text.
    SetRunText {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position.
        run: usize,
        /// The new text.
        text: String,
    },
    /// Replace the displayed text of one field run (`text:page-number`,
    /// `text:date`, `text:title`, ...), keeping its element and attributes:
    /// a field refresh. Bookmarks and other markers are refused.
    SetFieldText {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position.
        run: usize,
        /// The new text.
        text: String,
    },
    /// Set character formatting on a paragraph (`run: None`, through its
    /// paragraph style) or on one run: a `text:span`; plain text or a field,
    /// which a new span wraps; a hyperlink, whose content span carries
    /// it. A new automatic style derived from the node's own carries the
    /// properties; no existing style changes.
    SetTextProperties {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position, or `None` for the paragraph.
        run: Option<usize>,
        /// The properties to set.
        properties: TextPropertyUpdate,
    },
    /// Insert a paragraph at a final position, styled like its neighbour.
    InsertParagraph {
        /// The story.
        story: StoryRef,
        /// Zero-based final position.
        index: usize,
        /// The text.
        text: String,
    },
    /// Remove one paragraph (with a list item or list it alone fills).
    RemoveParagraph {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
    },
    /// Remove one run.
    RemoveRun {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position.
        run: usize,
    },
    /// Set or remove an object attribute.
    SetAttribute {
        /// The object.
        object: ObjectRef,
        /// The attribute.
        attribute: Attribute,
        /// The new lexical value; `None` removes it (names only).
        value: Option<String>,
    },
    /// Derive a graphic style with the given ODF attribute values.
    SetGraphicProperties {
        /// Object receiving the style.
        object: ObjectRef,
        /// Local graphic properties. The text area's writing mode belongs
        /// to the drawing style's paragraph properties.
        properties: Vec<(GraphicAttribute, String)>,
    },
    /// Append a text box with graphic and paragraph styles.
    InsertStyledTextBox {
        /// Zero-based page position.
        page: usize,
        /// Frame geometry and text.
        text_box: Box<NewTextBox>,
        /// Graphic overrides.
        properties: Vec<(GraphicAttribute, String)>,
        /// Character formatting for all new paragraphs.
        format: TextPropertyUpdate,
        /// Explicit stacking order.
        z_index: Option<u32>,
        /// A `draw:transform` that states the position in place of the
        /// frame's `svg:x` and `svg:y`.
        transform: Option<String>,
    },
    /// Update slide-show settings while preserving custom shows.
    SetShow {
        /// Presentation attributes and their XML lexical values.
        properties: Vec<(super::ShowAttribute, String)>,
    },
    /// Replace a picture's alternative text, preserving its separate title.
    SetPictureAlt {
        /// The picture frame.
        object: ObjectRef,
        /// The new alternative text.
        alt: String,
    },
    /// Override the direct drawing-page settings of a slide.
    SetPageSettings {
        /// Zero-based page position.
        page: usize,
        /// Requested settings.
        settings: PageSettings,
    },
    /// Rename a page.
    SetPageName {
        /// Zero-based page position.
        page: usize,
        /// The new unique name.
        name: String,
    },
    /// Append a text box to a slide's objects.
    InsertTextBox {
        /// Zero-based page position.
        page: usize,
        /// The text box.
        text_box: NewTextBox,
    },
    /// Append an image frame to a slide.
    InsertPicture {
        /// Zero-based page position.
        page: usize,
        /// Optional drawing name.
        name: Option<String>,
        /// Position and extent in SVG x, y, width, height order.
        geometry: Box<[String; 4]>,
        /// A `draw:transform` that states the position in place of `svg:x`
        /// and `svg:y`.
        transform: Option<String>,
        /// Accessible description.
        alt: Option<String>,
        /// Package reference or inline binary data.
        source: PictureSource,
    },
    /// Remove an object.
    RemoveObject {
        /// The object.
        object: ObjectRef,
    },
    /// Move a top-level object to a final z-order position.
    MoveObject {
        /// The object.
        object: ObjectRef,
        /// Zero-based final position among the page's objects.
        to: usize,
    },
    /// Exchange two top-level objects of one page.
    SwapObjects {
        /// One object.
        first: ObjectRef,
        /// The other object, on the same page.
        second: ObjectRef,
    },
    /// Insert a slide with optional placeholders and speaker notes.
    InsertSlide {
        /// Zero-based insertion position.
        index: usize,
        /// Name and model page.
        page: NewPage,
        /// Initial layout and text.
        content: Box<SlideContent>,
    },
    /// Insert a blank page at a final position.
    InsertPage {
        /// Zero-based final position.
        index: usize,
        /// The page.
        page: NewPage,
    },
    /// Remove a page; the last page cannot be removed.
    RemovePage {
        /// Zero-based page position.
        page: usize,
    },
    /// Move a page to a final position.
    MovePage {
        /// Zero-based page position.
        page: usize,
        /// Zero-based final position.
        to: usize,
    },
    /// Exchange two pages.
    SwapPages {
        /// One page.
        first: usize,
        /// The other page.
        second: usize,
    },
    /// Set (`href: Some`) a link run's target, and optionally its
    /// `office:title` (`title: Some(None)` removes it), or remove the link
    /// (`href: None`), keeping its content.
    SetRunLink {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position: a [`super::RunKind::Link`] run.
        run: usize,
        /// The new `xlink:href`, or `None` to unwrap the link.
        href: Option<String>,
        /// The new `office:title`; `None` keeps the current one.
        title: Option<Option<String>>,
    },
    /// Make a plain-text or span run a hyperlink: the run is wrapped in a
    /// `text:a` to `href`, with an optional `office:title`.
    LinkRun {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position: a text or span run.
        run: usize,
        /// The link target.
        href: String,
        /// The link's `office:title`.
        title: Option<String>,
    },
    /// Set (`Some`) or remove (`None`) what clicking an object does: its
    /// click listener (`office:event-listeners`), or the `draw:a` it sits in.
    SetShapeClick {
        /// The object.
        object: ObjectRef,
        /// The new action.
        click: Option<ShapeAction>,
    },
    /// Append a `text:line-break` to a paragraph.
    InsertLineBreak {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
    },
    /// Remove one `text:line-break` of a paragraph
    /// ([`super::parts::line_breaks`] order).
    RemoveLineBreak {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based line-break position.
        index: usize,
    },
}

/// What clicking a shape does ([`Change::SetShapeClick`]).
#[derive(Debug, Clone, PartialEq, Eq)]
#[non_exhaustive]
pub enum ShapeAction {
    /// Open a URL (`presentation:action="show"`).
    Url(String),
    /// Go to the page with this `draw:name` (`show` with `#name`).
    Page(String),
    /// Go to the first page.
    FirstPage,
    /// Go to the last page.
    LastPage,
    /// Go to the next page.
    NextPage,
    /// Go to the previous page.
    PreviousPage,
    /// End the show.
    Stop,
}

/// A checked replacement fragment.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Fragment {
    /// Escaped character data.
    Text(String),
    /// Balanced markup.
    Markup(String),
    /// One rewritten start tag.
    StartTag(String),
    /// The closing tag when a line becomes a connector.
    EndTag(String),
    /// Source markup relocated from another range of the same part.
    Relocated(Range<usize>),
    /// Removal.
    Delete,
}

impl Fragment {
    pub(crate) fn bytes<'a>(&'a self, xml: &'a str) -> &'a str {
        match self {
            Self::Text(text) | Self::Markup(text) | Self::StartTag(text) | Self::EndTag(text) => {
                text
            },
            Self::Relocated(range) => &xml[range.clone()],
            Self::Delete => "",
        }
    }
}

/// The splices of one change list, sorted and disjoint.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct Plan {
    pub(crate) edits: Vec<(Range<usize>, Fragment)>,
}

impl Plan {
    /// Whether the plan changes nothing.
    pub(crate) fn is_empty(&self) -> bool {
        self.edits.is_empty()
    }

    /// Assemble the changed text.
    pub(crate) fn assemble(&self, xml: &str) -> String {
        let added: usize = self
            .edits
            .iter()
            .map(|(_, fragment)| fragment.bytes(xml).len())
            .sum();
        let mut out = String::with_capacity(xml.len() + added);
        let mut cursor = 0;
        for (range, fragment) in &self.edits {
            out.push_str(&xml[cursor..range.start]);
            out.push_str(fragment.bytes(xml));
            cursor = range.end;
        }
        out.push_str(&xml[cursor..]);
        out
    }
}

fn invalid(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}

/// The refusal of a text set that would replace `element`, content that
/// is not text.
fn dropped(_element: &str) -> Error {
    unsupported(
        "an ODP text set would replace content that is not text: set the text of the runs \
         around it, or remove it first",
    )
}

fn unsupported(reason: &'static str) -> Error {
    Error::Refused(litchi_core::edit::Refusal::new(
        litchi_core::edit::RefusalKind::UnsupportedOperation,
        "odp.scene",
        reason,
    ))
}

fn missing(what: &str) -> Error {
    Error::InvalidFormat(format!("the ODP scene has no such {what}"))
}

fn zero_coordinate(raw: &str) -> bool {
    let raw = raw.trim();
    raw == "0" || litchi_odf_common::value::parse_length(raw).is_ok_and(|v| v.value() == 0.0)
}

struct Planner<'a> {
    source: Option<&'a crate::core::OwnedPackage>,
    roles: Option<Box<placeholders::Roles>>,
    xml: &'a str,
    scene: &'a Scene,
    edits: Vec<(Range<usize>, Fragment)>,
    /// Attribute changes per start tag: range, self-closing, changes.
    tags: BTreeMap<usize, (Range<usize>, Vec<(String, Option<String>)>)>,
    style_tags: litchi_odf_common::drawing::style::StyleTags,
    connector_ids: Option<std::collections::HashSet<String>>,
    /// New page names chosen in this plan.
    names: Vec<String>,
    /// Character formatting staged per formatted node.
    formats: Formats,
    drawings: Vec<&'a Change>,
    tables: Vec<&'a Change>,
}

/// Plan `changes` against `scene`, the index of `xml`.
#[cfg(test)]
pub(crate) fn plan(xml: &str, scene: &Scene, changes: &[Change]) -> Result<Plan> {
    plan_in(xml, scene, changes, None)
}
pub(super) fn plan_in(
    xml: &str,
    scene: &Scene,
    changes: &[Change],
    source: Option<&crate::core::OwnedPackage>,
) -> Result<Plan> {
    if scene.len != xml.len() {
        return Err(invalid("the ODP scene does not index this content"));
    }
    let mut planner = Planner {
        source,
        roles: None,
        xml,
        scene,
        edits: Vec::new(),
        tags: BTreeMap::new(),
        style_tags: Default::default(),
        connector_ids: None,
        names: Vec::new(),
        formats: Formats::default(),
        drawings: Vec::new(),
        tables: Vec::new(),
    };
    for change in changes {
        planner.change(change)?;
    }
    planner.finish_formats(changes)?;
    let mut edits = planner.edits;
    for (_, (range, attributes)) in planner.tags {
        let raw = planner
            .style_tags
            .get(range.start)
            .unwrap_or(&xml[range.clone()]);
        let tag = StartTag::parse(raw)?;
        let rewritten = tag.write(&attributes, raw.ends_with("/>"), false);
        if rewritten != raw {
            // Self-closing shapes and presentation settings are complete elements.
            let fragment = if raw.ends_with("/>") {
                Fragment::Markup(rewritten)
            } else {
                Fragment::StartTag(rewritten)
            };
            edits.push((range, fragment));
        }
    }
    // Insertions at one position keep their call order; a stable sort on
    // the start keeps it.
    edits.sort_by_key(|(range, _)| (range.start, range.end));
    let mut merged: Vec<(Range<usize>, Fragment)> = Vec::with_capacity(edits.len());
    for (range, fragment) in edits {
        if let Some((last, last_fragment)) = merged.last_mut() {
            let both_insertions =
                last.start == last.end && range.start == range.end && last.start == range.start;
            if both_insertions {
                if matches!(last_fragment, Fragment::Relocated(_))
                    || matches!(fragment, Fragment::Relocated(_))
                {
                    return Err(invalid("two ODP scene changes insert at the same position"));
                }
                if let Fragment::Markup(markup) = last_fragment {
                    markup.push_str(fragment.bytes(xml));
                    continue;
                }
                let joined = format!("{}{}", last_fragment.bytes(xml), fragment.bytes(xml));
                *last_fragment = Fragment::Markup(joined);
                continue;
            }
            if range.start < last.end {
                return Err(invalid("two ODP scene changes touch the same markup"));
            }
        }
        merged.push((range, fragment));
    }
    Ok(Plan { edits: merged })
}

impl<'a> Planner<'a> {
    fn prefix(&self, prefix: Option<&'a String>, _namespace: &str) -> Result<&'a str> {
        prefix
            .map(String::as_str)
            .ok_or_else(|| unsupported("the ODP content root does not bind the namespace"))
    }

    fn text_prefix(&self) -> Result<&'a str> {
        self.prefix(self.scene.prefixes.text.as_ref(), "text")
    }

    fn page(&self, page: usize) -> Result<&'a Page> {
        self.scene.pages.get(page).ok_or_else(|| missing("page"))
    }

    fn object(&self, object: &ObjectRef) -> Result<&'a Object> {
        self.scene.object(object).ok_or_else(|| missing("object"))
    }

    fn story(&self, story: &StoryRef) -> Result<&'a Story> {
        self.scene.story(story).ok_or_else(|| missing("text story"))
    }

    fn paragraph(&self, story: &StoryRef, paragraph: usize) -> Result<&'a Paragraph> {
        self.story(story)?
            .paragraphs
            .get(paragraph)
            .ok_or_else(|| missing("paragraph"))
    }

    fn push(&mut self, range: Range<usize>, fragment: Fragment) {
        self.edits.push((range, fragment));
    }

    fn change(&mut self, change: &'a Change) -> Result<()> {
        match change {
            Change::AreaFill { .. } => Ok(()),
            Change::SetConnector { object, connector } => {
                let shape = self.object(object)?;
                if !matches!(shape.kind(), ObjectKind::Line | ObjectKind::Connector) {
                    return Err(invalid("expected a line or connector"));
                }
                self.connector(object.page, Some(shape), connector, None)
            },
            Change::InsertConnector {
                page,
                connector,
                properties,
            } if properties.is_empty() && self.drawings.is_empty() => {
                self.connector(*page, None, connector, None)
            },
            Change::SetTableProperties { .. } => {
                self.tables.push(change);
                Ok(())
            },
            Change::SetStoryText { story, text } => self.set_story_text(story, text),
            Change::SetParagraphText {
                story,
                paragraph,
                text,
            } => self.set_paragraph_text(story, *paragraph, text),
            Change::WriteComment {
                page,
                index,
                annotation,
            } => {
                let (range, markup) =
                    crate::annotation::comment_splice(self.xml, *page, *index, annotation)?;
                self.push(range, Fragment::Markup(markup));
                Ok(())
            },
            Change::InsertNotes { page, text } => self.insert_notes(*page, text),
            Change::MergeCells { target, span } => self.merge_cells(target, *span),
            Change::InsertRun {
                story,
                paragraph,
                index,
                text,
            } => self.insert_run(story, *paragraph, *index, text),
            Change::SetRunText {
                story,
                paragraph,
                run,
                text,
            } => self.set_run_text(story, *paragraph, *run, text),
            Change::SetFieldText {
                story,
                paragraph,
                run,
                text,
            } => self.set_field_text(story, *paragraph, *run, text),
            Change::SetTextProperties {
                story,
                paragraph,
                run,
                properties,
            } => self.set_text_properties(story, *paragraph, *run, properties),
            Change::InsertParagraph { story, index, text } => {
                self.insert_paragraph(story, *index, text)
            },
            Change::RemoveParagraph { story, paragraph } => {
                let removal = self.paragraph(story, *paragraph)?.removal.clone();
                self.push(removal, Fragment::Delete);
                Ok(())
            },
            Change::RemoveRun {
                story,
                paragraph,
                run,
            } => {
                let paragraph = self.paragraph(story, *paragraph)?;
                let run = paragraph.runs.get(*run).ok_or_else(|| missing("run"))?;
                self.push(run.range.clone(), Fragment::Delete);
                Ok(())
            },
            Change::SetAttribute {
                object,
                attribute,
                value,
            } => self.set_attribute(object, *attribute, value.as_deref()),
            Change::SetShow { properties } => {
                let prefix =
                    self.prefix(self.scene.prefixes.presentation.as_ref(), "presentation")?;
                let mut added = Vec::new();
                for (key, value) in properties {
                    if !self.scene.valid_show_value(*key, value) {
                        return Err(invalid("invalid slide-show setting or unknown start page"));
                    }
                    if self.scene.show_attribute(self.xml, *key).as_ref() == Some(value) {
                        continue;
                    }
                    let name = format!("{prefix}:{key}");
                    if let Some(tag) = &self.scene.settings_tag {
                        self.tag(tag, name, Some(value.clone()));
                    } else {
                        added.push((name, Some(value.clone())));
                    }
                }
                if !added.is_empty() {
                    let at = self.scene.body_end.ok_or_else(|| missing("presentation"))?;
                    self.push(
                        at..at,
                        Fragment::Markup(properties_tag(prefix, "settings", &added)),
                    );
                }
                Ok(())
            },
            Change::SetPictureAlt { object, alt } => {
                let frame = self.object(object)?;
                if frame.content() != super::FrameContent::Image || alt.trim() != alt {
                    return Err(invalid(
                        "picture alt text requires an image and no outer whitespace",
                    ));
                }
                self.frame_title(frame, alt, true)
            },
            Change::SetPageName { page, name } => self.set_page_name(*page, name),
            Change::InsertPicture {
                page,
                name,
                geometry,
                transform,
                alt,
                source,
            } => self.insert_picture(
                *page,
                name.as_deref(),
                geometry,
                transform.as_deref(),
                alt.as_deref(),
                source,
            ),
            Change::InsertTextBox { page, text_box } => {
                self.insert_text_box(*page, text_box, None, None, None, None)
            },
            Change::SetPageSettings { .. }
            | Change::InsertConnector { .. }
            | Change::InsertStyledTextBox { .. }
            | Change::SetGraphicProperties { .. } => {
                self.drawings.push(change);
                Ok(())
            },
            Change::RemoveObject { object } => self.remove_object(object),
            Change::MoveObject { object, to } => self.move_object(object, *to),
            Change::SwapObjects { first, second } => self.swap_objects(first, second),
            Change::InsertPage { index, page } => self.insert_page(*index, page, None),
            Change::InsertSlide {
                index,
                page,
                content,
            } => self.insert_page(*index, page, Some(content)),
            Change::RemovePage { page } => self.remove_page(*page),
            Change::MovePage { page, to } => self.move_page(*page, *to),
            Change::SwapPages { first, second } => self.swap_pages(*first, *second),
            Change::SetRunLink {
                story,
                paragraph,
                run,
                href,
                title,
            } => self.set_run_link(story, *paragraph, *run, href.as_deref(), title.as_ref()),
            Change::SetShapeClick { object, click } => self.set_shape_click(object, click.as_ref()),
            Change::LinkRun {
                story,
                paragraph,
                run,
                href,
                title,
            } => self.link_run(story, *paragraph, *run, href, title.as_deref()),
            Change::InsertLineBreak { story, paragraph } => {
                self.insert_line_break(story, *paragraph)
            },
            Change::RemoveLineBreak {
                story,
                paragraph,
                index,
            } => {
                let paragraph = self.paragraph(story, *paragraph)?;
                let breaks = super::parts::line_breaks(self.xml, paragraph);
                let range = breaks
                    .get(*index)
                    .cloned()
                    .ok_or_else(|| missing("line break"))?;
                self.push(range, Fragment::Delete);
                Ok(())
            },
        }
    }

    fn root_tag(&self) -> Result<StartTag<'_>> {
        let start = self
            .xml
            .find('<')
            .ok_or_else(|| invalid("ODP content has no root element"))?;
        let mut cursor = start;
        // Skip the declaration and comments to the root start tag.
        while self.xml[cursor..].starts_with("<?") || self.xml[cursor..].starts_with("<!") {
            let end = self.xml[cursor..]
                .find('>')
                .ok_or_else(|| invalid("ODP content prologue is malformed"))?;
            cursor += end + 1;
            cursor += self.xml[cursor..]
                .find('<')
                .ok_or_else(|| invalid("ODP content has no root element"))?;
        }
        let end = self.xml[cursor..]
            .find('>')
            .ok_or_else(|| invalid("ODP content root is malformed"))?;
        StartTag::parse(&self.xml[cursor..=cursor + end])
    }

    /// The prefix the content root binds to `uri`.
    fn root_prefix(&self, uri: &str, _namespace: &str) -> Result<String> {
        self.root_tag()?
            .prefix_of(uri)
            .map(str::to_owned)
            .ok_or_else(|| unsupported("the ODP content root does not bind the namespace"))
    }

    fn set_run_link(
        &mut self,
        story: &StoryRef,
        paragraph: usize,
        run: usize,
        href: Option<&str>,
        title: Option<&Option<String>>,
    ) -> Result<()> {
        let paragraph = self.paragraph(story, paragraph)?;
        let run = paragraph.runs.get(run).ok_or_else(|| missing("run"))?;
        if run.kind != RunKind::Link {
            return Err(unsupported("the ODP run is not a hyperlink"));
        }
        let (tag_range, content, range) = match &run.wrapped {
            None => (&run.start_tag, &run.content, &run.range),
            Some(link) => (&link.start_tag, &link.content, &link.range),
        };
        let Some(href) = href else {
            if run.wrapped.is_none()
                && let Some(style) = run.style_name()
            {
                let prefix = self.text_prefix()?;
                let markup = format!(
                    r#"<{prefix}:span {prefix}:style-name="{}">{}</{prefix}:span>"#,
                    escape_attribute(style),
                    &self.xml[run.content.clone()]
                );
                self.push(run.range.clone(), Fragment::Markup(markup));
                return Ok(());
            }
            // Unwrap: delete the start and end tags, keep the content.
            if content.is_empty() && tag_range.end == range.end {
                self.push(range.clone(), Fragment::Delete);
                return Ok(());
            }
            self.push(tag_range.clone(), Fragment::Delete);
            self.push(content.end..range.end, Fragment::Delete);
            return Ok(());
        };
        let raw = &self.xml[tag_range.clone()];
        let tag = StartTag::parse(raw)?;
        let href_key = match tag.key_of_local("href") {
            Some(key) => key.to_owned(),
            None => format!(
                "{}:href",
                self.root_prefix("http://www.w3.org/1999/xlink", "XLink")?
            ),
        };
        if run.href.as_deref() != Some(href) {
            self.tag(&tag_range.clone(), href_key, Some(href.to_owned()));
        }
        if let Some(title) = title {
            let current = super::parts::link_title(self.xml, run);
            if current.as_ref() != title.as_ref() {
                let key = match tag.key_of_local("title") {
                    Some(key) => key.to_owned(),
                    None => format!(
                        "{}:title",
                        self.prefix(self.scene.prefixes.office.as_ref(), "office")?
                    ),
                };
                self.tag(&tag_range.clone(), key, title.clone());
            }
        }
        Ok(())
    }

    fn link_run(
        &mut self,
        story: &StoryRef,
        paragraph: usize,
        run: usize,
        href: &str,
        title: Option<&str>,
    ) -> Result<()> {
        let paragraph = self.paragraph(story, paragraph)?;
        let run = paragraph.runs.get(run).ok_or_else(|| missing("run"))?;
        if !matches!(run.kind, RunKind::Text | RunKind::Span) {
            return Err(unsupported(
                "only a plain-text or span ODP run can become a hyperlink",
            ));
        }
        let text = self.text_prefix()?;
        let xlink = self.root_prefix("http://www.w3.org/1999/xlink", "XLink")?;
        let mut open = format!(
            "<{text}:a {xlink}:type=\"simple\" {xlink}:href=\"{}\"",
            escape_attribute(href)
        );
        if let Some(title) = title {
            let office = self.prefix(self.scene.prefixes.office.as_ref(), "office")?;
            open.push_str(&format!(" {office}:title=\"{}\"", escape_attribute(title)));
        }
        open.push('>');
        let range = run.content.clone();
        let markup = format!("{open}{}</{text}:a>", &self.xml[range.clone()]);
        if run.kind == RunKind::Span && run.start_tag.end == run.range.end {
            return self.expand(run.range.clone(), &markup);
        }
        self.push(range, Fragment::Markup(markup));
        Ok(())
    }

    fn insert_line_break(&mut self, story: &StoryRef, paragraph: usize) -> Result<()> {
        let prefix = self.text_prefix()?;
        let paragraph = self.paragraph(story, paragraph)?;
        let markup = format!("<{prefix}:line-break/>");
        match super::parts::line_break_insertion(paragraph) {
            Some(offset) => self.push(offset..offset, Fragment::Markup(markup)),
            None => {
                let raw = &self.xml[paragraph.start_tag.clone()];
                let open = open_tag(raw)?;
                let qname = paragraph_qname(raw)?;
                self.push(
                    paragraph.range.clone(),
                    Fragment::Markup(format!("{open}{markup}</{qname}>")),
                );
            },
        }
        Ok(())
    }

    /// The paragraphs of `text` (one per line) in the style of `story`'s
    /// first paragraph, its list wrappers included.
    fn story_markup(
        &self,
        story: &Story,
        text: &str,
        paragraph_style: Option<&str>,
    ) -> Result<String> {
        let prefix = self.text_prefix()?;
        let (wrappers, start, end) = match story.paragraphs.first() {
            Some(first) => (
                first.wrappers.as_slice(),
                template(&self.xml[first.start_tag.clone()])?,
                paragraph_qname(&self.xml[first.start_tag.clone()])?,
            ),
            None => {
                let style = paragraph_style.map_or_else(String::new, |name| {
                    format!(r#" {prefix}:style-name="{name}""#)
                });
                (
                    &[][..],
                    format!("<{prefix}:p{style}>"),
                    format!("{prefix}:p"),
                )
            },
        };
        let mut out = String::with_capacity(text.len() + 64);
        let (outer, inner) = match wrappers.split_first() {
            Some((outer, inner)) => (Some(outer), inner),
            None => (None, &[][..]),
        };
        if let Some(outer) = outer {
            out.push_str(&template(&self.xml[outer.start_tag.clone()])?);
        }
        for line in text.split('\n') {
            for wrapper in inner {
                out.push_str(&template(&self.xml[wrapper.start_tag.clone()])?);
            }
            out.push_str(&start);
            super::markup::append_text(&mut out, prefix, line)?;
            out.push_str("</");
            out.push_str(&end);
            out.push('>');
            for wrapper in inner.iter().rev() {
                out.push_str("</");
                out.push_str(&wrapper.qname);
                out.push('>');
            }
        }
        if let Some(outer) = outer {
            out.push_str("</");
            out.push_str(&outer.qname);
            out.push('>');
        }
        Ok(out)
    }

    fn set_story_text(&mut self, reference: &StoryRef, text: &str) -> Result<()> {
        let story = self.story(reference)?;
        if story.text() == text {
            return Ok(());
        }
        if !text.is_empty() && reference.cell.is_none() {
            self.activate_placeholder(reference)?;
        }
        if let Some(paragraph) = story.paragraphs.iter().find(|p| !p.objects.is_empty()) {
            return Err(dropped(&paragraph.objects[0].1));
        }
        let markup = self.story_markup(story, text, None)?;
        if let Some(empty) = &story.empty {
            return self.expand(empty.clone(), &markup);
        }
        if !story.replaceable {
            return Err(unsupported(
                "this ODP text story holds content other than paragraphs and lists",
            ));
        }
        self.push(story.range.clone(), Fragment::Markup(markup));
        Ok(())
    }

    fn set_paragraph_text(&mut self, story: &StoryRef, index: usize, text: &str) -> Result<()> {
        let paragraph = self.paragraph(story, index)?;
        if paragraph.text == text {
            return Ok(());
        }
        if let Some((_, name)) = paragraph.objects.first() {
            return Err(dropped(name));
        }
        let prefix = self.text_prefix()?;
        let encoded = encode(prefix, text)?;
        self.replace_content(
            paragraph.range.clone(),
            paragraph.start_tag.clone(),
            paragraph.content.clone(),
            paragraph.empty,
            &encoded,
        )
    }

    /// Replace the content of an element (a paragraph or a span) with
    /// encoded text: a character-data splice when possible, else the whole
    /// element.
    fn replace_content(
        &mut self,
        range: Range<usize>,
        start_tag: Range<usize>,
        content: Range<usize>,
        empty: bool,
        encoded: &Encoded,
    ) -> Result<()> {
        if !empty && encoded.plain {
            let fragment = if encoded.markup.is_empty() {
                Fragment::Delete
            } else if encoded.markup.trim().is_empty() {
                return self.replace_element(range, start_tag, encoded);
            } else {
                Fragment::Text(encoded.markup.clone())
            };
            if content.is_empty() && fragment == Fragment::Delete {
                return Ok(());
            }
            self.push(content, fragment);
            return Ok(());
        }
        self.replace_element(range, start_tag, encoded)
    }

    fn replace_element(
        &mut self,
        range: Range<usize>,
        start_tag: Range<usize>,
        encoded: &Encoded,
    ) -> Result<()> {
        let raw = &self.xml[start_tag];
        let name = StartTag::parse(raw)?.name.to_owned();
        let mut markup = open_tag(raw)?;
        markup.push_str(&encoded.markup);
        markup.push_str("</");
        markup.push_str(&name);
        markup.push('>');
        self.push(range, Fragment::Markup(markup));
        Ok(())
    }

    fn set_run_text(
        &mut self,
        story: &StoryRef,
        index: usize,
        run: usize,
        text: &str,
    ) -> Result<()> {
        let paragraph = self.paragraph(story, index)?;
        let selected = paragraph.runs.get(run).ok_or_else(|| missing("run"))?;
        if selected.text == text {
            return Ok(());
        }
        let content = selected
            .wrapped
            .as_ref()
            .map_or(&selected.content, |el| &el.content);
        if let Some((_, name)) = paragraph
            .objects
            .iter()
            .find(|(start, _)| content.contains(start))
        {
            return Err(dropped(name));
        }
        let prefix = self.text_prefix()?;
        let encoded = encode(prefix, text)?;
        match selected.kind {
            RunKind::Link => {
                let (range, tag) = selected
                    .wrapped
                    .as_ref()
                    .map_or((&selected.range, &selected.start_tag), |link| {
                        (&link.range, &link.start_tag)
                    });
                self.replace_element(range.clone(), tag.clone(), &encoded)
            },
            RunKind::Span => {
                let tag_end = if selected.content.start > selected.range.start {
                    selected.content.start
                } else {
                    selected.range.end
                };
                let empty = selected.content.start == selected.range.end;
                self.replace_content(
                    selected.range.clone(),
                    selected.range.start..tag_end,
                    selected.content.clone(),
                    empty,
                    &encoded,
                )
            },
            RunKind::Text => {
                if encoded.plain && !encoded.markup.trim().is_empty() {
                    self.push(selected.range.clone(), Fragment::Text(encoded.markup));
                    return Ok(());
                }
                if encoded.markup.is_empty() {
                    self.push(selected.range.clone(), Fragment::Delete);
                    return Ok(());
                }
                // Rebuild the paragraph around the run.
                let raw = &self.xml[paragraph.start_tag.clone()];
                let name = StartTag::parse(raw)?.name.to_owned();
                let mut markup = open_tag(raw)?;
                markup.push_str(&self.xml[paragraph.content.start..selected.range.start]);
                markup.push_str(&encoded.markup);
                markup.push_str(&self.xml[selected.range.end..paragraph.content.end]);
                markup.push_str("</");
                markup.push_str(&name);
                markup.push('>');
                self.push(paragraph.range.clone(), Fragment::Markup(markup));
                Ok(())
            },
            RunKind::Field => Err(unsupported("ODP field runs are computed and cannot be set")),
        }
    }

    fn set_field_text(
        &mut self,
        story: &StoryRef,
        index: usize,
        run: usize,
        text: &str,
    ) -> Result<()> {
        let paragraph = self.paragraph(story, index)?;
        let selected = paragraph.runs.get(run).ok_or_else(|| missing("run"))?;
        if selected.kind != RunKind::Field {
            return Err(invalid("the ODP run is not a field"));
        }
        // A formatted field is the field element inside its span.
        let (element, content) = match &selected.wrapped {
            Some(field) => (field.range.clone(), field.content.clone()),
            None => (selected.range.clone(), selected.content.clone()),
        };
        let tag_end = if content.start > element.start {
            content.start
        } else {
            element.end
        };
        let name = StartTag::parse(&self.xml[element.start..tag_end])?.name;
        let local = name.rsplit(':').next().unwrap_or(name);
        if !TEXT_FIELDS.contains(&local) {
            return Err(unsupported(
                "this ODP field run holds no displayed text to refresh",
            ));
        }
        if selected.text == text {
            return Ok(());
        }
        let range = element;
        let empty = content.start == range.end;
        let prefix = self.text_prefix()?;
        let encoded = encode(prefix, text)?;
        self.replace_content(
            range.clone(),
            range.start..tag_end,
            content,
            empty,
            &encoded,
        )
    }

    fn insert_paragraph(&mut self, reference: &StoryRef, index: usize, text: &str) -> Result<()> {
        let story = self.story(reference)?;
        let prefix = self.text_prefix()?;
        let content = encode(prefix, text)?.markup;
        if index > story.paragraphs.len() {
            return Err(invalid("the ODP paragraph position is outside the story"));
        }
        let Some(neighbour) = story
            .paragraphs
            .get(index.saturating_sub(1))
            .or_else(|| story.paragraphs.first())
        else {
            let markup = format!("<{prefix}:p>{content}</{prefix}:p>");
            if let Some(empty) = &story.empty {
                return self.expand(empty.clone(), &markup);
            }
            if story.insertion == usize::MAX {
                return Err(unsupported("this ODP text story has no insertion point"));
            }
            self.push(story.insertion..story.insertion, Fragment::Markup(markup));
            return Ok(());
        };
        let after = index > 0;
        let p_start = template(&self.xml[neighbour.start_tag.clone()])?;
        let p_name = paragraph_qname(&self.xml[neighbour.start_tag.clone()])?;
        let mut markup = String::new();
        let item = neighbour
            .wrappers
            .iter()
            .rev()
            .find(|wrapper| wrapper.item)
            .zip(neighbour.item.clone());
        let at = match item {
            Some((wrapper, range)) => {
                markup.push_str(&template(&self.xml[wrapper.start_tag.clone()])?);
                markup.push_str(&p_start);
                markup.push_str(&content);
                markup.push_str(&format!("</{p_name}></{}>", wrapper.qname));
                if after { range.end } else { range.start }
            },
            None => {
                markup.push_str(&p_start);
                markup.push_str(&content);
                markup.push_str(&format!("</{p_name}>"));
                if after {
                    neighbour.range.end
                } else {
                    neighbour.range.start
                }
            },
        };
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }

    /// Replace a self-closing element with its open form holding `content`.
    fn expand(&mut self, element: Range<usize>, content: &str) -> Result<()> {
        let raw = &self.xml[element.clone()];
        let name = StartTag::parse(raw)?.name.to_owned();
        let mut markup = open_tag(raw)?;
        markup.push_str(content);
        markup.push_str("</");
        markup.push_str(&name);
        markup.push('>');
        self.push(element, Fragment::Markup(markup));
        Ok(())
    }

    fn tag(&mut self, range: &Range<usize>, key: String, value: Option<String>) {
        let entry = self
            .tags
            .entry(range.start)
            .or_insert_with(|| (range.clone(), Vec::new()));
        if let Some(existing) = entry.1.iter_mut().find(|(name, _)| *name == key) {
            existing.1 = value;
        } else {
            entry.1.push((key, value));
        }
    }

    fn set_attribute(
        &mut self,
        reference: &ObjectRef,
        attribute: Attribute,
        value: Option<&str>,
    ) -> Result<()> {
        let object = self.object(reference)?;
        let (prefix, local, current) = match attribute {
            Attribute::ZIndex => (
                self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?,
                "z-index",
                object.z_index(),
            ),
            Attribute::Name => (
                self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?,
                "name",
                object.name.as_deref(),
            ),
            Attribute::Transform => {
                if value.is_some() {
                    for (local, old) in [("x", object.x()), ("y", object.y())] {
                        if old.is_some() {
                            let svg = self.svg_prefix(object)?;
                            self.tag(&object.start_tag, format!("{svg}:{local}"), None);
                        }
                    }
                }
                let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
                (draw, "transform", object.transform())
            },
            Attribute::MirrorHorizontal | Attribute::MirrorVertical => {
                let tag = super::parts::shape_geometry(self.xml, object)
                    .ok_or_else(|| unsupported("only a custom shape can be mirrored"))?;
                let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
                let vertical = attribute == Attribute::MirrorVertical;
                let local = ["mirror-horizontal", "mirror-vertical"][usize::from(vertical)];
                self.tag(&tag, format!("{draw}:{local}"), value.map(str::to_owned));
                return Ok(());
            },
            geometry => {
                if matches!(object.kind, ObjectKind::Line | ObjectKind::Connector) {
                    return Err(unsupported(
                        "ODP lines and connectors are placed by their end points",
                    ));
                }
                let Some(position) = value else {
                    return Err(unsupported("ODP object geometry cannot be removed"));
                };
                let staged = self
                    .tags
                    .get(&object.start_tag.start)
                    .and_then(|(_, changes)| {
                        changes
                            .iter()
                            .find(|(name, _)| name.ends_with(":transform"))
                    })
                    .map(|(_, value)| value.as_deref());
                if matches!(geometry, Attribute::X | Attribute::Y)
                    && let Some(transform) = object.transform()
                    && (transform.contains("translate") || transform.contains("rotate"))
                    // A second axis in this splice must see the first staged
                    // axis or the removal of the transform.
                    && let Some(current) = staged.unwrap_or(Some(transform))
                {
                    let axis = usize::from(geometry == Attribute::Y);
                    let value = position;
                    let updated = if let Some((before, mut xy, after)) = super::translation(current)
                    {
                        if xy[axis] == value {
                            return Ok(());
                        }
                        xy[axis] = value;
                        format!("{before}{} {}{after}", xy[0], xy[1])
                    } else if current.contains("rotate")
                        && !current.contains("translate")
                        && object.x().is_none_or(zero_coordinate)
                        && object.y().is_none_or(zero_coordinate)
                    {
                        // Only nonzero SVG coordinates contribute a rotated offset.
                        let mut xy = [object.x().unwrap_or("0cm"), object.y().unwrap_or("0cm")];
                        xy[axis] = value;
                        format!("{current} translate ({} {})", xy[0], xy[1])
                    } else {
                        return Err(unsupported(
                            "the ODP transform has no unambiguous translation to edit",
                        ));
                    };
                    let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
                    self.tag(
                        &object.start_tag,
                        format!("{draw}:transform"),
                        Some(updated),
                    );
                    return Ok(());
                }
                let (local, current) = match geometry {
                    Attribute::X => ("x", object.x.as_deref()),
                    Attribute::Y => ("y", object.y.as_deref()),
                    Attribute::Width => ("width", object.width.as_deref()),
                    _ => ("height", object.height.as_deref()),
                };
                (self.svg_prefix(object)?, local, current)
            },
        };
        let key = format!("{prefix}:{local}");
        // The value of the source replaces another one staged before.
        let staged = self
            .tags
            .get(&object.start_tag.start)
            .is_some_and(|(_, changes)| changes.iter().any(|(name, _)| *name == key));
        if current != value || staged {
            self.tag(&object.start_tag, key, value.map(str::to_owned));
        }
        Ok(())
    }

    fn svg_prefix(&self, object: &Object) -> Result<&'a str> {
        match self.scene.prefixes.svg.as_deref() {
            Some(svg) => Ok(svg),
            None => StartTag::parse(&self.xml[object.start_tag.clone()])?
                .prefix_of(litchi_odf_common::namespace::SVGNS)
                .ok_or_else(|| unsupported("the frame has no SVG namespace binding")),
        }
    }

    fn set_page_name(&mut self, index: usize, name: &str) -> Result<()> {
        let page = self.page(index)?;
        if page.name.as_deref() == Some(name) {
            return Ok(());
        }
        if name.is_empty() {
            return Err(invalid("an ODP page name cannot be empty"));
        }
        if self
            .scene
            .pages
            .iter()
            .enumerate()
            .any(|(other, page)| other != index && page.name.as_deref() == Some(name))
            || self.names.iter().any(|taken| taken == name)
        {
            return Err(invalid("another ODP page already has this name"));
        }
        if let Some(old) = &page.name
            && referenced(self.xml, old, &page.start_tag)
        {
            return Err(unsupported(
                "the ODP page name is referenced by links or custom shows",
            ));
        }
        let prefix = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let range = page.start_tag.clone();
        self.names.push(name.to_owned());
        self.tag(&range, format!("{prefix}:name"), Some(name.to_owned()));
        Ok(())
    }

    fn objects(&self, reference: &ObjectRef) -> Result<&'a [Object]> {
        let page = self.page(reference.page)?;
        let mut objects = match reference.scope {
            Scope::Page => page.objects.as_slice(),
            Scope::Notes => {
                &page
                    .notes
                    .as_ref()
                    .ok_or_else(|| missing("notes page"))?
                    .objects
            },
        };
        let Some((_, parents)) = reference.path.split_last() else {
            return Err(missing("object"));
        };
        for &index in parents {
            objects = &objects.get(index).ok_or_else(|| missing("group"))?.children;
        }
        Ok(objects)
    }

    fn remove_object(&mut self, reference: &ObjectRef) -> Result<()> {
        if reference.scope == Scope::Notes {
            return Err(unsupported("ODP notes-page objects cannot be removed"));
        }
        let object = self.object(reference)?;
        if let Some(id) = &object.id
            && (referenced(self.xml, id, &object.start_tag)
                || self.connected(&self.page(reference.page)?.objects, id))
        {
            return Err(unsupported(
                "the ODP object is referenced by an animation or another object",
            ));
        }
        self.push(object.range.clone(), Fragment::Delete);
        Ok(())
    }

    fn move_object(&mut self, reference: &ObjectRef, to: usize) -> Result<()> {
        let objects = self.objects(reference)?;
        let from = *reference.path.last().ok_or_else(|| missing("object"))?;
        let object = objects.get(from).ok_or_else(|| missing("object"))?;
        if to >= objects.len() {
            return Err(invalid("the ODP object position is outside the page"));
        }
        if to == from {
            return Ok(());
        }
        let at = if to > from {
            objects[to].range.end
        } else {
            objects[to].range.start
        };
        self.push(object.range.clone(), Fragment::Delete);
        self.push(at..at, Fragment::Relocated(object.range.clone()));
        Ok(())
    }

    fn swap_objects(&mut self, first: &ObjectRef, second: &ObjectRef) -> Result<()> {
        if first.page != second.page
            || first.scope != second.scope
            || first.path.len() != second.path.len()
            || first.path[..first.path.len() - 1] != second.path[..second.path.len() - 1]
        {
            return Err(unsupported(
                "ODP objects can be exchanged within one list only",
            ));
        }
        if first == second {
            return Ok(());
        }
        let left = self.object(first)?.range.clone();
        let right = self.object(second)?.range.clone();
        self.push(left.clone(), Fragment::Relocated(right.clone()));
        self.push(right, Fragment::Relocated(left));
        Ok(())
    }

    fn unique_page_name(&self) -> String {
        let mut number = self.scene.pages.len() + 1;
        loop {
            let name = format!("page{number}");
            if !self
                .scene
                .pages
                .iter()
                .any(|page| page.name.as_deref() == Some(name.as_str()))
                && !self.names.contains(&name)
            {
                return name;
            }
            number += 1;
        }
    }

    fn insert_page(
        &mut self,
        index: usize,
        page: &NewPage,
        content: Option<&SlideContent>,
    ) -> Result<()> {
        let count = self.scene.pages.len();
        if index > count {
            return Err(invalid("the ODP page position is outside the presentation"));
        }
        let like = page
            .like
            .unwrap_or_else(|| index.saturating_sub(1).min(count.saturating_sub(1)));
        let model = self.scene.pages.get(like);
        let master = match (page.master.as_deref(), model) {
            (Some(master), _) => master,
            (None, Some(model)) => model
                .master_page
                .as_deref()
                .ok_or_else(|| unsupported("the model ODP page names no master page"))?,
            (None, None) => {
                return Err(unsupported(
                    "a new ODP page needs a master page or an existing page to copy from",
                ));
            },
        };
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let name = match &page.name {
            Some(name) => {
                if self
                    .scene
                    .pages
                    .iter()
                    .any(|page| page.name.as_deref() == Some(name))
                    || self.names.iter().any(|taken| taken == name)
                {
                    return Err(invalid("another ODP page already has this name"));
                }
                name.clone()
            },
            None => self.unique_page_name(),
        };
        let mut markup = format!("<{draw}:page {draw}:name=\"{}\"", escape_attribute(&name));
        if let Some(style) = model.and_then(|model| model.style_name.as_ref()) {
            markup.push_str(&format!(
                " {draw}:style-name=\"{}\"",
                escape_attribute(style)
            ));
        }
        markup.push_str(&format!(
            " {draw}:master-page-name=\"{}\"",
            escape_attribute(master)
        ));
        let layout = content
            .and_then(|c| c.layout.as_deref())
            .or_else(|| model.and_then(Page::layout))
            .filter(|s| !s.is_empty());
        if content.is_some() || layout.is_some() {
            let presentation = self.bind_presentation(&mut markup);
            if let Some(layout) = layout {
                markup.push_str(&format!(
                    r#" {presentation}:presentation-page-layout-name="{}""#,
                    escape_attribute(layout)
                ));
            }
        }
        if let Some(content) = content {
            self.prepare_roles(
                master,
                layout,
                [
                    content.title.is_some(),
                    content.text.is_some(),
                    content.notes.is_some(),
                ],
            )?;
            self.slide_body(&mut markup, content, draw)?;
        } else {
            markup.push_str("/>");
        }
        self.names.push(name);
        let at = match self.scene.pages.get(index) {
            Some(next) => next.range.start,
            None => match self.scene.pages.last() {
                Some(last) => last.range.end,
                None => self
                    .scene
                    .body_end
                    .ok_or_else(|| unsupported("the ODP content has no presentation body"))?,
            },
        };
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }

    fn check_page_removable(&self, page: &Page) -> Result<()> {
        if let Some(name) = &page.name
            && referenced(self.xml, name, &page.start_tag)
        {
            return Err(unsupported(
                "the ODP page is referenced by links or custom shows",
            ));
        }
        Ok(())
    }

    fn remove_page(&mut self, index: usize) -> Result<()> {
        let page = self.page(index)?;
        if self.scene.pages.len() == 1 {
            return Err(invalid("the last ODP page cannot be removed"));
        }
        self.check_page_removable(page)?;
        self.push(page.range.clone(), Fragment::Delete);
        Ok(())
    }

    fn move_page(&mut self, index: usize, to: usize) -> Result<()> {
        let page = self.page(index)?;
        let count = self.scene.pages.len();
        if to >= count {
            return Err(invalid("the ODP page position is outside the presentation"));
        }
        if to == index {
            return Ok(());
        }
        let at = if to > index {
            self.scene.pages[to].range.end
        } else {
            self.scene.pages[to].range.start
        };
        self.push(page.range.clone(), Fragment::Delete);
        self.push(at..at, Fragment::Relocated(page.range.clone()));
        Ok(())
    }

    fn swap_pages(&mut self, first: usize, second: usize) -> Result<()> {
        let left = self.page(first)?.range.clone();
        let right = self.page(second)?.range.clone();
        if first == second {
            return Ok(());
        }
        self.push(left.clone(), Fragment::Relocated(right.clone()));
        self.push(right, Fragment::Relocated(left));
        Ok(())
    }
}

fn paragraph_qname(raw: &str) -> Result<String> {
    Ok(StartTag::parse(raw)?.name.to_owned())
}

/// Whether `token` occurs in `xml` as a whole token (bounded by quotes,
/// `#`, commas or spaces) outside `own`, the start tag that defines it.
fn referenced(xml: &str, token: &str, own: &Range<usize>) -> bool {
    if token.is_empty() {
        return false;
    }
    let escaped = escape_attribute(token);
    let boundary =
        |byte: Option<u8>| matches!(byte, None | Some(b'"' | b'\'' | b'#' | b',' | b' '));
    let bytes = xml.as_bytes();
    let mut from = 0;
    while let Some(found) = xml[from..].find(escaped.as_str()) {
        let start = from + found;
        let end = start + escaped.len();
        from = start + 1;
        if own.contains(&start) {
            continue;
        }
        let before = start.checked_sub(1).map(|index| bytes[index]);
        let after = bytes.get(end).copied();
        if boundary(before) && boundary(after) && matches!(before, Some(b'"' | b'#' | b',' | b' '))
        {
            return true;
        }
    }
    false
}

impl Scene {
    /// Whether an explicit slide-show value is valid in this presentation.
    #[must_use]
    pub fn valid_show_value(&self, key: super::ShowAttribute, value: &str) -> bool {
        use super::ShowAttribute::*;
        match key {
            Animations | TransitionOnClick => {
                matches!(value, "enabled" | "disabled")
            },
            Endless | ForceManual => matches!(value, "true" | "false"),
            StartPage => self.pages().iter().any(|page| page.name() == Some(value)),
            Pause => crate::Settings {
                pause: Some(value.to_owned()),
                ..Default::default()
            }
            .validate()
            .is_ok(),
        }
    }
}

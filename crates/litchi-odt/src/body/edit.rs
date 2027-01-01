//! Lossless body edits: typed changes to nodes of one source [`super::Tree`],
//! compiled into non-overlapping byte splices of the exact source parts.
//!
//! Every staged edit names nodes of the tree of the edit's source package.
//! Staging validates the edit against that tree and refuses an edit whose
//! bytes overlap another node's pending change (a node inside a replaced or
//! removed element), so a later failure never depends on edit order. Edits
//! to one node merge; insertions at one offset keep sequential semantics.
//! Compilation derives the automatic styles formatting edits need, splices
//! `content.xml` (and `meta.xml` for metadata), and publishes one package
//! through audited source-provenance splices: every byte outside the
//! changed ranges keeps its source spelling.

mod cell;
pub(super) mod comment;
pub mod controls;
mod defaults;
pub(super) mod drawing;
pub(super) mod edges;
mod label_fonts;
mod layout;
pub(super) mod levels;
pub(super) mod link;
mod list_ids;
pub(super) mod named;
mod note;
mod note_numbering;
mod numbering;
mod page;
mod paragraph;
pub(super) mod regions;
mod review;
pub(super) mod ruby;
pub(super) mod table;
mod tabs;
pub(super) mod toc;
pub(super) mod value;

use std::collections::{BTreeMap, HashSet};
use std::ops::Range;

use litchi_core::{Error, Result};
use quick_xml::Reader;
use quick_xml::events::Event;

use super::kept::Kept;
use super::properties::{ParagraphPropertyUpdate, TextPropertyUpdate, check_length_text};
use super::xml::{self, Ns, Prefixes};
use super::{Attribute, AutomaticInsert, Body, Kind, Node, NodeId, Style};
use crate::Document;
use crate::core::{AuthoredXmlFragment, XmlSourcePart, XmlSplicePublication};
use crate::metadata::Field as Metadata;
use litchi_odf_common::metadata::Publication;

/// The largest number of cells one inserted table may create.
const MAX_GENERATED_CELLS: usize = 16_384;
/// The largest package one body publication writes.
const MAX_PACKAGE_BYTES: usize = 64 * 1024 * 1024;

/// Where an inserted node goes among its parent's content.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum Placement {
    /// Before the parent's first child.
    Start,
    /// After the parent's last child.
    End,
    /// Immediately before this child of the parent.
    Before(NodeId),
    /// Immediately after this child of the parent.
    After(NodeId),
}

/// A parent and a placement within it.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct Location {
    /// The node that receives the new child.
    pub parent: NodeId,
    /// Where among its children.
    pub placement: Placement,
}

impl Location {
    /// `placement` within `parent`.
    #[must_use]
    pub const fn new(parent: NodeId, placement: Placement) -> Self {
        Self { parent, placement }
    }
}

/// A node an insertion creates.
#[derive(Clone, Debug, PartialEq)]
#[non_exhaustive]
pub enum NewNode {
    /// A paragraph (`text:p`) with plain text and an optional style.
    Paragraph {
        /// The text; spaces, tabs and line feeds are kept.
        text: String,
        /// An existing paragraph style.
        style: Option<String>,
    },
    /// A paragraph with direct formatting layered over an optional style.
    FormattedParagraph {
        /// The paragraph text.
        text: String,
        /// An existing paragraph style.
        style: Option<String>,
        /// Character and paragraph formatting.
        properties: Box<(TextPropertyUpdate, ParagraphPropertyUpdate)>,
    },
    /// A heading (`text:h`) of outline level 1–10.
    Heading {
        /// The text.
        text: String,
        /// The outline level.
        level: u8,
        /// An existing paragraph style.
        style: Option<String>,
    },
    /// A run (`text:span`) with optional character formatting.
    Span {
        /// The text.
        text: String,
        /// Formatting for a new automatic text style.
        properties: TextPropertyUpdate,
    },
    /// A run based on an existing character style.
    StyledSpan {
        /// The text.
        text: String,
        /// The name of the text style.
        style: String,
        /// Direct formatting layered over the style.
        properties: TextPropertyUpdate,
    },
    /// An inert hyperlink (`text:a`).
    Hyperlink {
        /// The target IRI.
        href: String,
        /// The text.
        text: String,
    },
    /// A hyperlink with attributes or formatting.
    Link(Box<link::NewLink>),
    /// A point bookmark (`text:bookmark`).
    Bookmark {
        /// The bookmark name.
        name: String,
    },
    /// A table of empty cells.
    Table {
        /// Rows, at least one.
        rows: usize,
        /// Columns, at least one.
        columns: usize,
    },
    /// An empty row with as many cells as the table's first row spans.
    Row,
    /// An empty row with direct height and pagination properties.
    StyledRow {
        /// Row height and keep-together values in OpenDocument spelling.
        properties: Vec<(table::TableProperty, String)>,
    },
    /// A list of plain items.
    List {
        /// One paragraph per item.
        items: Vec<String>,
    },
    /// A list item with one paragraph.
    ListItem {
        /// The text.
        text: String,
    },
    /// A section holding one empty paragraph.
    Section {
        /// The section name.
        name: String,
    },
    /// A footnote with one paragraph.
    Footnote {
        /// The note text.
        text: String,
    },
    /// An endnote with one paragraph.
    Endnote {
        /// The note text.
        text: String,
    },
    /// A footnote or endnote with one formatted paragraph.
    FormattedNote {
        /// Whether the note goes to the end of the document.
        endnote: bool,
        /// The note text.
        text: String,
        /// Character and paragraph formatting.
        properties: Box<(TextPropertyUpdate, ParagraphPropertyUpdate)>,
    },
    /// An annotation with its fields and optional range.
    Comment(Box<comment::NewComment>),
    /// An annotation (comment) with one paragraph.
    Annotation {
        /// The comment text.
        text: String,
        /// The author (`dc:creator`).
        author: Option<String>,
    },
}

impl NewNode {
    /// The kind of node the insertion creates.
    #[must_use]
    pub const fn kind(&self) -> Kind {
        match self {
            Self::Paragraph { .. } | Self::FormattedParagraph { .. } => Kind::Paragraph,
            Self::Heading { .. } => Kind::Heading,
            Self::Span { .. } | Self::StyledSpan { .. } => Kind::Span,
            Self::Hyperlink { .. } | Self::Link(_) => Kind::Hyperlink,
            Self::Bookmark { .. } => Kind::Bookmark,
            Self::Table { .. } => Kind::Table,
            Self::Row | Self::StyledRow { .. } => Kind::Row,
            Self::List { .. } => Kind::List,
            Self::ListItem { .. } => Kind::ListItem,
            Self::Section { .. } => Kind::Section,
            Self::Footnote { .. } | Self::FormattedNote { endnote: false, .. } => Kind::Footnote,
            Self::Endnote { .. } | Self::FormattedNote { .. } => Kind::Endnote,
            Self::Annotation { .. } | Self::Comment(_) => Kind::Annotation,
        }
    }
}

/// Whether a node of kind `child` may be inserted into, or moved into, a
/// node of kind `parent`.
#[must_use]
pub const fn admits(parent: Kind, child: Kind) -> bool {
    use Kind as K;
    match child {
        K::Paragraph => matches!(
            parent,
            K::Body
                | K::Section
                | K::Cell
                | K::TextBox
                | K::Footnote
                | K::Endnote
                | K::ListItem
                | K::Annotation
        ),
        K::Heading | K::List => matches!(
            parent,
            K::Body | K::Section | K::Cell | K::TextBox | K::Footnote | K::Endnote | K::ListItem
        ),
        K::Table | K::Section => matches!(
            parent,
            K::Body | K::Section | K::Cell | K::TextBox | K::Footnote | K::Endnote
        ),
        K::Span | K::Text | K::Bookmark => {
            matches!(parent, K::Paragraph | K::Heading | K::Hyperlink)
        },
        K::Hyperlink | K::Footnote | K::Endnote | K::Annotation | K::Frame => {
            matches!(parent, K::Paragraph | K::Heading)
        },
        K::Row => matches!(parent, K::Table),
        K::ListItem => matches!(parent, K::List),
        _ => false,
    }
}

#[derive(Clone, Debug, Default)]
struct NodeEdit {
    comment: Option<Box<comment::CommentUpdate>>,
    attributes: Vec<(Ns, &'static str, Option<String>)>,
    text: Option<String>,
    /// What a text set keeps: elements of the old content that add no text, at
    /// their character offsets.
    kept: Vec<Kept>,
    text_properties: Option<TextPropertyUpdate>,
    paragraph_properties: Option<ParagraphPropertyUpdate>,
    numbering: Option<Box<numbering::Label>>,
    table: Vec<(table::TableProperty, String)>,
    cell_paragraph: Option<String>,
    cell_value: Option<Box<value::CellValue>>,
    stale: bool,
    copied_result: bool,
    shifted_formula: bool,
    cell_label: bool,
    update_headers: bool,
    update_merges: bool,
    /// Raw replacement of the whole element (move source, swap).
    replacement: Option<Replacement>,
}

impl NodeEdit {
    fn formula_edit(&self) -> bool {
        self.stale || self.shifted_formula
    }

    fn replaces_content(&self) -> bool {
        self.text.is_some() || self.replacement.is_some()
    }
}

#[derive(Clone, Debug)]
enum Replacement {
    Remove,
    Bytes(Range<usize>, NodeId),
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Claim {
    /// The start tag only.
    StartTag,
    /// The whole element, content included.
    Whole,
}

#[derive(Clone, Debug)]
enum Fragment {
    Markup(String),
    Row(String),
    Copy(Range<usize>, NodeId),
}

/// Body edits staged against one source tree.
#[derive(Debug, Default)]
pub(crate) struct BodyEdits {
    pictures: Option<Box<drawing::Pictures>>,
    cell_formats: Vec<NodeId>,
    grid: Option<(NodeId, NodeId, table::grid::GridEdit)>,
    sequence: usize,
    inputs: std::collections::HashMap<NodeId, usize>,
    nodes: BTreeMap<u32, NodeEdit>,
    claims: Claims,
    /// Inserted fragments per offset, in final order.
    inserts: BTreeMap<usize, Vec<Fragment>>,
    /// Content appended to empty parent elements, per parent.
    expansions: BTreeMap<u32, Vec<Fragment>>,
    /// End markers (`text:bookmark-end`, `office:annotation-end`) removed
    /// with their start.
    marker_removals: Vec<Range<usize>>,
    metadata: litchi_odf_common::metadata::Assignments,
    styles: StyleAllocator,
    generated: Generated,
    /// Text field replacements: each field's bytes and its new markup.
    fields: Vec<(Range<usize>, String)>,
    /// The body's text field ranges, scanned on the first field edit.
    field_ranges: Option<Vec<Range<usize>>>,
    rubies: Option<Box<ruby::Rubies>>,
    ruby_edits: Vec<Splice>,
    control_edits: Vec<Splice>,
    reviews: Vec<(Range<usize>, AuthoredXmlFragment)>,
    /// Header and footer text and shared flat styles in `styles.xml`.
    regions: Vec<(Range<usize>, String)>,
    named_splices: Vec<Splice>,
    flat_page: Vec<Splice>,
    named_inserts: String,
    label_names: HashSet<String>,
    list_fonts: Option<Box<label_fonts::Staged>>,
    pub(crate) named_style: bool,
    pub(crate) missing_index_pages: usize,
    pub(crate) kept_index_entries: bool,
    /// The part index, built on the first region edit.
    parts: Option<Box<super::Parts>>,
    region_styles: Option<Box<StyleAllocator>>,
}

/// Names and counters for generated tables, sections and notes.
#[derive(Debug, Default)]
struct Generated {
    next_comment: Option<u32>,
    comment_extension: bool,
    tables: usize,
    notes: Option<Box<note::Notes>>,
}

/// Claimed source ranges by start offset. Claims of different nodes never
/// overlap (staging refuses that), so a range meets at most the claims that
/// start inside it and the claims of the one start before it.
#[derive(Debug, Default)]
struct Claims {
    by_start: BTreeMap<usize, Vec<(usize, u32, Claim)>>,
}

impl Claims {
    fn push(&mut self, id: u32, range: Range<usize>, claim: Claim) {
        self.by_start
            .entry(range.start)
            .or_default()
            .push((range.end, id, claim));
    }

    fn pop(&mut self, start: usize) {
        if let Some(list) = self.by_start.get_mut(&start) {
            list.pop();
            if list.is_empty() {
                self.by_start.remove(&start);
            }
        }
    }

    /// Whether a claim of a node other than `except` overlaps `range`.
    fn overlaps(&self, range: &Range<usize>, except: Option<u32>, whole_only: bool) -> bool {
        let hit = |start: usize, list: &Vec<(usize, u32, Claim)>| {
            list.iter().any(|(end, id, claim)| {
                Some(*id) != except
                    && (!whole_only || *claim == Claim::Whole)
                    && overlaps(range, &(start..*end))
            })
        };
        self.by_start
            .range(range.start..range.end.max(range.start + 1))
            .any(|(start, list)| hit(*start, list))
            || self
                .by_start
                .range(..range.start)
                .next_back()
                .is_some_and(|(start, list)| hit(*start, list))
    }

    /// Whether `offset` lies strictly inside a claim.
    fn splits(&self, offset: usize) -> bool {
        self.by_start
            .range(..offset)
            .next_back()
            .is_some_and(|(_, list)| list.iter().any(|(end, _, _)| offset < *end))
    }
}

#[cold]
#[inline(never)]
fn invalid(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}

fn node(body: Body<'_>, id: NodeId) -> Result<Node<'_>> {
    body.node(id)
        .ok_or_else(|| invalid(format!("ODT body node {} does not exist", id.index())))
}

fn start_tag_range(node: Node<'_>) -> Range<usize> {
    let start = node.range().start;
    start..start + node.start_tag().len()
}

fn overlaps(left: &Range<usize>, right: &Range<usize>) -> bool {
    left.start < right.end && right.start < left.end
}

impl BodyEdits {
    pub(crate) fn flat_projection() -> Self {
        let mut edits = Self::default();
        edits.styles.shared = true;
        edits
    }

    fn check_claim(
        &self,
        body: Body<'_>,
        id: NodeId,
        range: &Range<usize>,
        claim: Claim,
    ) -> Result<()> {
        if self
            .nodes
            .get(&id.0)
            .is_some_and(|edit| edit.replacement.is_some())
        {
            return Err(invalid(
                "an ODT body node that is removed, moved or swapped cannot be edited again in the same transaction",
            ));
        }
        if self.claims.overlaps(range, Some(id.0), false) {
            return Err(invalid(
                "ODT body edits overlap: one edited node lies inside another node this transaction replaces",
            ));
        }
        if self
            .inserts
            .range(range.start + 1..range.end.max(range.start + 1))
            .next()
            .is_some()
        {
            return Err(invalid(
                "ODT body edits overlap: an insertion lies inside a node this transaction replaces",
            ));
        }
        // A start tag cannot enclose another element. Scanning every
        // expanded paragraph for each formatting edit would be quadratic.
        if claim == Claim::Whole {
            for parent in self.expansions.keys() {
                if *parent != id.0
                    && body
                        .node(NodeId(*parent))
                        .is_some_and(|parent| overlaps(&parent.range(), range))
                {
                    return Err(invalid(
                        "ODT body edits overlap: an insertion grows an element this transaction replaces",
                    ));
                }
            }
        }
        for marker in &self.marker_removals {
            if overlaps(marker, range) {
                return Err(invalid(
                    "ODT body edits overlap: a removed bookmark or comment end lies inside an edited node",
                ));
            }
        }
        Ok(())
    }

    fn claim(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        range: Range<usize>,
        claim: Claim,
    ) -> Result<()> {
        self.check_claim(body, id, &range, claim)?;
        self.claims.push(id.0, range, claim);
        Ok(())
    }

    fn edit_mut(&mut self, id: NodeId) -> &mut NodeEdit {
        self.nodes.entry(id.0).or_default()
    }

    /// Replace the text of a paragraph, heading, run, hyperlink, cell, list
    /// item, text box, note or annotation.
    pub(crate) fn set_text(&mut self, body: Body<'_>, id: NodeId, text: String) -> Result<()> {
        let target = node(body, id)?;
        xml::check_text(&text, "text")?;
        match target.kind() {
            Kind::Paragraph
            | Kind::Heading
            | Kind::Span
            | Kind::Text
            | Kind::Hyperlink
            | Kind::Cell
            | Kind::ListItem
            | Kind::TextBox
            | Kind::Footnote
            | Kind::Endnote
            | Kind::Annotation => {},
            other => {
                return Err(invalid(format!(
                    "ODT {other:?} nodes have no settable text"
                )));
            },
        }
        if self.expansions.contains_key(&id.0) {
            return Err(invalid(
                "ODT body edits overlap: a node that received an insertion cannot have its text replaced",
            ));
        }
        let kept = super::kept::plan(target)?;
        if !kept.is_empty() && self.edit_adjacent(target, &text, &kept)? {
            self.changed_input(target);
            return Ok(());
        }
        self.claim(body, id, target.range(), Claim::Whole)?;
        let edit = self.edit_mut(id);
        edit.text = Some(text);
        edit.cell_value = None;
        edit.kept = kept;
        self.changed_input(target);
        Ok(())
    }

    /// Replace the displayed text of the text field at `range`, keeping its
    /// element and attributes.
    pub(crate) fn set_field_text(
        &mut self,
        body: Body<'_>,
        range: Range<usize>,
        text: &str,
    ) -> Result<()> {
        xml::check_text(text, "text")?;
        if self.field_ranges.is_none() {
            self.field_ranges = Some(
                super::fields::text_fields(body)?
                    .iter()
                    .map(super::fields::TextField::range)
                    .collect(),
            );
        }
        let known = self.field_ranges.as_ref().is_some_and(|ranges| {
            ranges
                .binary_search_by_key(&range.start, |known| known.start)
                .is_ok_and(|index| ranges[index] == range)
        });
        if !known {
            return Err(invalid("the ODT text field does not exist in this body"));
        }
        if self.fields.iter().any(|(held, _)| overlaps(held, &range)) {
            return Err(invalid(
                "an ODT text field is edited twice in one transaction",
            ));
        }
        let pseudo = NodeId(u32::MAX - u32::try_from(self.fields.len()).unwrap_or(0));
        self.claim(body, pseudo, range.clone(), Claim::Whole)?;
        let markup = super::fields::render(body, range.clone(), text);
        self.changed_at(body, range.start);
        self.fields.push((range, markup));
        Ok(())
    }

    /// Replace the text of the header or footer region at `range` (a
    /// [`super::parts::Region::range`] of this body's part index) with one
    /// paragraph.
    pub(crate) fn set_region_text(
        &mut self,
        body: Body<'_>,
        range: Range<usize>,
        text: &str,
    ) -> Result<()> {
        xml::check_text(text, "text")?;
        if self.parts.is_none() {
            self.parts = Some(Box::new(super::Parts::build(body)?));
        }
        let parts = self
            .parts
            .as_deref()
            .ok_or_else(|| invalid("ODT part index"))?;
        let region = parts
            .view(body)
            .regions()
            .find(|region| region.range() == range)
            .ok_or_else(|| {
                invalid("the ODT header or footer region does not exist in this document")
            })?;
        if self.regions.iter().any(|(held, _)| {
            overlaps(held, &range) || held.start == range.start || range.contains(&held.start)
        }) {
            return Err(invalid(
                "an ODT header or footer region is edited twice in one transaction",
            ));
        }
        if let Some(splice) = region.text_replacement(text)? {
            self.regions.push(splice);
        }
        Ok(())
    }

    /// Set or remove one typed attribute.
    pub(crate) fn set_attribute(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        attribute: Attribute,
        value: Option<String>,
    ) -> Result<()> {
        let target = node(body, id)?;
        let kind = target.kind();
        let (ns, local) = attribute.qualified(kind).ok_or_else(|| {
            invalid(format!(
                "ODT {kind:?} nodes have no {attribute:?} attribute"
            ))
        })?;
        if kind == Kind::Hyperlink
            && attribute == Attribute::Href
            && value.is_some()
            && target.attribute(attribute).as_deref() == value.as_deref()
        {
            // A later assignment can undo an earlier one in this edit.
            if let Some(edit) = self.nodes.get_mut(&id.0) {
                edit.attributes.retain(|(n, k, _)| *n != ns || *k != local);
            }
            return Ok(());
        }
        validate_attribute(body, attribute, value.as_deref())?;
        if kind == Kind::Hyperlink && attribute == Attribute::Href && target.href_prefix().is_none()
        {
            return Err(Error::Unsupported(
                "the hyperlink has no XLink namespace binding".into(),
            ));
        }
        if kind == Kind::Table
            && attribute == Attribute::StyleName
            && target.style_name().as_deref() == value.as_deref()
        {
            return Ok(());
        }
        if kind == Kind::Text {
            // Plain character data needs a span to carry its style.
            if let Some(style) = &value {
                check_text_style(body, style)?;
            }
            self.claim(body, id, target.range(), Claim::Whole)?;
        } else {
            self.claim(body, id, start_tag_range(target), Claim::StartTag)?;
        }
        let edit = self.edit_mut(id);
        edit.attributes
            .retain(|(held_ns, held_local, _)| !(*held_ns == ns && *held_local == local));
        edit.attributes.push((ns, local, value));
        Ok(())
    }

    /// Set character formatting through a derived automatic style.
    pub(crate) fn set_text_properties(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        properties: &TextPropertyUpdate,
    ) -> Result<()> {
        let target = node(body, id)?;
        properties.validate()?;
        let range = match target.kind() {
            Kind::Span | Kind::Paragraph | Kind::Heading => start_tag_range(target),
            Kind::Text => target.range(),
            other => {
                return Err(invalid(format!(
                    "ODT {other:?} nodes have no character formatting"
                )));
            },
        };
        let claim = if target.kind() == Kind::Text {
            Claim::Whole
        } else {
            Claim::StartTag
        };
        self.claim(body, id, range, claim)?;
        self.edit_mut(id)
            .text_properties
            .get_or_insert_with(TextPropertyUpdate::default)
            .merge(properties);
        Ok(())
    }

    /// Set paragraph formatting through a derived automatic style.
    pub(crate) fn set_paragraph_properties(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        properties: &ParagraphPropertyUpdate,
    ) -> Result<()> {
        let target = node(body, id)?;
        properties.validate()?;
        if !matches!(target.kind(), Kind::Paragraph | Kind::Heading) {
            return Err(invalid(format!(
                "ODT {:?} nodes have no paragraph formatting",
                target.kind()
            )));
        }
        let label = self.stage_numbering(target, properties.numbering, properties.list_index)?;
        self.claim(body, id, start_tag_range(target), Claim::StartTag)?;
        self.edit_mut(id).merge_paragraph(properties, label);
        Ok(())
    }

    /// Remove one node and everything inside it.
    pub(crate) fn remove(&mut self, body: Body<'_>, id: NodeId) -> Result<()> {
        let target = node(body, id)?;
        if target.kind() != Kind::Row {
            check_detachable(target)?;
        }
        self.detach(body, target)?;
        if target.kind() == Kind::Row
            && let Some(table) = target.parent()
        {
            if table::rows::merged(target) {
                self.edit_mut(table.id()).update_merges = true;
            }
            if body.data(id).header_row {
                self.edit_mut(table.id()).update_headers = true;
            }
        }
        self.changed_input(target);
        self.removed_pictures(target);
        self.edit_mut(id).replacement = Some(Replacement::Remove);
        Ok(())
    }

    fn detach(&mut self, body: Body<'_>, target: Node<'_>) -> Result<()> {
        let id = target.id();
        if self.nodes.contains_key(&id.0) || self.expansions.contains_key(&id.0) {
            return Err(invalid(
                "an ODT body node edited in this transaction cannot also be removed, moved or swapped",
            ));
        }
        self.claim(body, id, target.range(), Claim::Whole)?;
        // A range bookmark or annotation loses its end marker with it.
        if let Some(end) = end_marker(target) {
            if self.claims.overlaps(&end, None, false) {
                return Err(invalid(
                    "ODT body edits overlap: the end marker of a removed node lies inside another edited node",
                ));
            }
            self.marker_removals.push(end);
        }
        Ok(())
    }

    /// Insert a new node.
    pub(crate) fn insert(
        &mut self,
        body: Body<'_>,
        location: Location,
        new: &NewNode,
    ) -> Result<()> {
        let parent = node(body, location.parent)?;
        if !parent.admits(new.kind()) {
            return Err(invalid(format!(
                "ODT {:?} nodes cannot hold a new {:?}",
                parent.kind(),
                new.kind()
            )));
        }
        if let NewNode::Comment(comment) = new {
            return self.insert_comment(body, location, comment);
        }
        let markup = self.render(body, parent, new)?;
        let fragment = if new.kind() == Kind::Row {
            Fragment::Row(markup)
        } else {
            Fragment::Markup(markup)
        };
        self.place(body, parent, location.placement, fragment)?;
        if matches!(
            new.kind(),
            Kind::Text
                | Kind::Paragraph
                | Kind::Heading
                | Kind::Span
                | Kind::Hyperlink
                | Kind::List
                | Kind::ListItem
        ) {
            self.changed_input(parent);
        }
        Ok(())
    }

    /// Preserve the style allocation order of separately committed paragraph
    /// formatting and run appends. Each command starts a new deduplication
    /// group and chooses the first unused name in its own style family.
    pub(crate) fn append_body_run(
        &mut self,
        body: Body<'_>,
        parent: NodeId,
        run: &NewNode,
    ) -> Result<()> {
        if let Some(edit) = self.nodes.get_mut(&parent.0)
            && (edit.text_properties.is_some() || edit.paragraph_properties.is_some())
        {
            let name = self.styles.derive(
                body,
                StyleFamily::Paragraph,
                None,
                edit.text_properties.as_ref(),
                edit.paragraph_properties.as_ref(),
            )?;
            edit.text_properties = None;
            edit.paragraph_properties = None;
            edit.attributes.push((Ns::Text, "style-name", Some(name)));
        }
        self.styles.keys.clear();
        // A formatted note derives a paragraph style, which counts with those
        // of the paragraphs.
        let character = !matches!(run.kind(), Kind::Footnote | Kind::Endnote);
        if character {
            std::mem::swap(&mut self.styles.counter, &mut self.styles.run_counter);
        }
        let result = self.insert(body, Location::new(parent, Placement::End), run);
        if character {
            std::mem::swap(&mut self.styles.counter, &mut self.styles.run_counter);
        }
        self.styles.keys.clear();
        result
    }

    /// Move one node to `location`, keeping its bytes.
    pub(crate) fn relocate(
        &mut self,
        body: Body<'_>,
        id: NodeId,
        location: Location,
    ) -> Result<()> {
        let target = node(body, id)?;
        let parent = node(body, location.parent)?;
        let same_parent = target.parent().map(Node::id) == Some(parent.id());
        let merged_row = target.kind() == Kind::Row && same_parent && table::rows::merged(target);
        if merged_row {
            table::rows::check_move(target)?;
        } else {
            check_detachable(target)?;
        }
        let fits = admits(parent.kind(), target.kind()) && parent.admits_content(target);
        if !(same_parent || fits) {
            return Err(invalid(format!(
                "ODT {:?} nodes cannot hold a moved {:?}",
                parent.kind(),
                target.kind()
            )));
        }
        let range = target.block_range();
        if overlaps(&parent.range(), &range) && parent.range().start >= range.start {
            return Err(invalid("an ODT body node cannot move into itself"));
        }
        if let Placement::Before(anchor) | Placement::After(anchor) = location.placement {
            if anchor == id {
                return Ok(());
            }
        }
        if self.nodes.contains_key(&id.0) || self.expansions.contains_key(&id.0) {
            return Err(invalid(
                "an ODT body node edited in this transaction cannot also be moved",
            ));
        }
        self.check_claim(body, id, &range, Claim::Whole)?;
        self.claims.push(id.0, range.clone(), Claim::Whole);
        let start = range.start;
        if let Err(error) = self.place(body, parent, location.placement, Fragment::Copy(range, id))
        {
            self.claims.pop(start);
            return Err(error);
        }
        self.changed_input(target);
        if !matches!(
            target.kind(),
            Kind::Annotation | Kind::Footnote | Kind::Endnote | Kind::Frame | Kind::Bookmark
        ) {
            self.changed_input(parent);
        }
        if merged_row {
            self.edit_mut(parent.id()).update_merges = true;
        }
        self.edit_mut(id).replacement = Some(Replacement::Remove);
        Ok(())
    }

    /// Exchange two nodes' bytes.
    pub(crate) fn swap(&mut self, body: Body<'_>, left: NodeId, right: NodeId) -> Result<()> {
        if left == right {
            return Ok(());
        }
        let a = node(body, left)?;
        let b = node(body, right)?;
        check_detachable(a)?;
        check_detachable(b)?;
        let (ra, rb) = (a.block_range(), b.block_range());
        let (left_index, right_index) = (body.index_at(ra.start), body.index_at(rb.start));
        if left_index != right_index
            && let Some(start) = left_index.or(right_index)
        {
            let name = xml::tag_name(&body.content()[start..]);
            return Err(invalid(format!(
                "cannot swap across the boundary of {name}"
            )));
        }
        if overlaps(&ra, &rb) {
            return Err(invalid(
                "one ODT body node cannot swap with a node it contains",
            ));
        }
        let fits = |place: Node<'_>, node: Node<'_>| {
            place
                .parent()
                .is_some_and(|p| admits(p.kind(), node.kind()) && p.admits_content(node))
        };
        if a.parent().map(Node::id) != b.parent().map(Node::id) && !(fits(a, b) && fits(b, a)) {
            return Err(invalid(format!(
                "ODT {:?} and {:?} nodes cannot exchange places",
                a.kind(),
                b.kind()
            )));
        }
        for id in [left, right] {
            if self.nodes.contains_key(&id.0) || self.expansions.contains_key(&id.0) {
                return Err(invalid(
                    "an ODT body node edited in this transaction cannot also be swapped",
                ));
            }
        }
        self.check_claim(body, left, &ra, Claim::Whole)?;
        self.check_claim(body, right, &rb, Claim::Whole)?;
        self.claims.push(left.0, ra.clone(), Claim::Whole);
        self.claims.push(right.0, rb.clone(), Claim::Whole);
        self.changed_input(a);
        self.changed_input(b);
        self.edit_mut(left).replacement = Some(Replacement::Bytes(rb, right));
        self.edit_mut(right).replacement = Some(Replacement::Bytes(ra, left));
        Ok(())
    }

    /// Set the keyword list, one `meta:keyword` per keyword; an empty list
    /// removes them.
    pub(crate) fn set_metadata_keywords(&mut self, keywords: Vec<String>) -> Result<()> {
        for keyword in &keywords {
            xml::check_text(keyword, "metadata value")?;
        }
        self.metadata
            .set_keywords(&keywords)
            .map_err(|error| match error {
                litchi_odf_common::Error::Core(error) => error,
                other => invalid(other.to_string()),
            })
    }

    /// Set or remove one `meta.xml` property.
    pub(crate) fn set_metadata(&mut self, field: Metadata, value: Option<String>) -> Result<()> {
        if let Some(value) = &value {
            xml::check_text(value, "metadata value")?;
        }
        self.metadata
            .set(field, value.as_deref())
            .map_err(|error| match error {
                litchi_odf_common::Error::Core(error) => error,
                other => invalid(other.to_string()),
            })
    }

    fn place(
        &mut self,
        body: Body<'_>,
        parent: Node<'_>,
        placement: Placement,
        fragment: Fragment,
    ) -> Result<()> {
        let (offset, prepend) = match placement {
            Placement::Start => (first_offset(parent), true),
            Placement::End => (last_offset(parent), false),
            Placement::Before(anchor) => (
                Some(child_of(body, parent, anchor)?.block_range().start),
                false,
            ),
            Placement::After(anchor) => (
                Some(child_of(body, parent, anchor)?.block_range().end),
                true,
            ),
        };
        if parent.kind() == Kind::Body
            && let Some(at) = offset
        {
            body.check_index_boundary(at)?;
        }
        if self
            .nodes
            .get(&parent.id().0)
            .is_some_and(NodeEdit::replaces_content)
        {
            return Err(invalid(
                "ODT body edits overlap: an insertion targets a node this transaction replaces",
            ));
        }
        let Some(offset) = offset else {
            // An empty element grows content of its own.
            if self
                .claims
                .overlaps(&parent.range(), Some(parent.id().0), true)
            {
                return Err(invalid(
                    "ODT body edits overlap: an insertion targets a node inside another replaced node",
                ));
            }
            let list = self.expansions.entry(parent.id().0).or_default();
            if prepend {
                list.insert(0, fragment);
            } else {
                list.push(fragment);
            }
            return Ok(());
        };
        if self.claims.splits(offset) {
            return Err(invalid(
                "ODT body edits overlap: an insertion lies inside a node this transaction replaces",
            ));
        }
        for marker in &self.marker_removals {
            if marker.start < offset && offset < marker.end {
                return Err(invalid("ODT body insertion splits a removed marker"));
            }
        }
        if parent.kind() == Kind::Table
            && let Placement::Before(anchor) | Placement::After(anchor) = placement
            && table::rows::merged(node(body, anchor)?)
        {
            self.edit_mut(parent.id()).update_merges = true;
        }
        let list = self.inserts.entry(offset).or_default();
        if prepend {
            list.insert(0, fragment);
        } else {
            list.push(fragment);
        }
        Ok(())
    }

    fn render(&mut self, body: Body<'_>, parent: Node<'_>, new: &NewNode) -> Result<String> {
        let prefixes = body.prefixes();
        let mut out = String::new();
        if !matches!(new, NewNode::FormattedParagraph { properties, .. } if properties.1.numbering.is_some())
        {
            self.styles.lists.break_sequence();
        }
        match new {
            NewNode::FormattedParagraph {
                text,
                style,
                properties,
            } => {
                self.formatted_paragraph(body, &mut out, text, style.as_deref(), properties)?;
            },
            NewNode::Paragraph { text, style } | NewNode::Heading { text, style, .. } => {
                xml::check_text(text, "paragraph text")?;
                let (local, level) = match new {
                    NewNode::Heading { level, .. } => {
                        if !(1..=10).contains(level) {
                            return Err(invalid("ODT heading levels run from 1 to 10"));
                        }
                        ("h", Some(*level))
                    },
                    _ => ("p", None),
                };
                prefixes.tag(&mut out, "<", Ns::Text, local, "");
                if let Some(level) = level {
                    push_attribute(
                        &mut out,
                        prefixes,
                        Ns::Text,
                        "outline-level",
                        &level.to_string(),
                    );
                }
                if let Some(style) = style {
                    check_style(body, style)?;
                    push_attribute(&mut out, prefixes, Ns::Text, "style-name", style);
                }
                close_element(&mut out, prefixes, Ns::Text, local, &mut |out| {
                    xml::encode_text(out, prefixes, text);
                });
            },
            NewNode::Span { text, properties }
            | NewNode::StyledSpan {
                text, properties, ..
            } => {
                let base = if let NewNode::StyledSpan { style, .. } = new {
                    check_text_style(body, style)?;
                    Some(style.as_str())
                } else {
                    None
                };
                xml::check_text(text, "run text")?;
                properties.validate()?;
                prefixes.tag(&mut out, "<", Ns::Text, "span", "");
                if properties.is_empty() {
                    if let Some(name) = base {
                        push_attribute(&mut out, prefixes, Ns::Text, "style-name", name);
                    }
                } else {
                    let name = self.styles.derive(
                        body,
                        StyleFamily::Text,
                        base,
                        Some(properties),
                        None,
                    )?;
                    push_attribute(&mut out, prefixes, Ns::Text, "style-name", &name);
                }
                close_element(&mut out, prefixes, Ns::Text, "span", &mut |out| {
                    xml::encode_text(out, prefixes, text);
                });
            },
            NewNode::Hyperlink { href, text } => {
                let link = link::NewLink {
                    href: href.clone(),
                    text: text.clone(),
                    ..Default::default()
                };
                self.render_link(&mut out, body, &link)?;
            },
            NewNode::Link(link) => self.render_link(&mut out, body, link)?,
            NewNode::Bookmark { name } => {
                validate_attribute(body, Attribute::Name, Some(name))?;
                prefixes.tag(&mut out, "<", Ns::Text, "bookmark", "");
                push_attribute(&mut out, prefixes, Ns::Text, "name", name);
                out.push_str("/>");
            },
            NewNode::Table { rows, columns } => {
                if *rows == 0
                    || *columns == 0
                    || rows.saturating_mul(*columns) > MAX_GENERATED_CELLS
                {
                    return Err(invalid(format!(
                        "an inserted ODT table holds 1 to {MAX_GENERATED_CELLS} cells"
                    )));
                }
                let name = self.table_name(body);
                prefixes.tag(&mut out, "<", Ns::Table, "table", "");
                push_attribute(&mut out, prefixes, Ns::Table, "name", &name);
                out.push('>');
                prefixes.tag(&mut out, "<", Ns::Table, "table-column", "");
                if *columns > 1 {
                    push_attribute(
                        &mut out,
                        prefixes,
                        Ns::Table,
                        "number-columns-repeated",
                        &columns.to_string(),
                    );
                }
                out.push_str("/>");
                for _ in 0..*rows {
                    render_row(&mut out, prefixes, *columns, None, &[]);
                }
                prefixes.tag(&mut out, "</", Ns::Table, "table", ">");
            },
            NewNode::Row | NewNode::StyledRow { .. } => {
                let columns = table_columns(parent);
                if columns == 0 || columns > MAX_GENERATED_CELLS {
                    return Err(invalid(
                        "a row can only be added to an ODT table whose first row has cells",
                    ));
                }
                let style = match new {
                    NewNode::StyledRow { properties } => {
                        Some(table::row_style(body, properties, &mut self.styles)?)
                    },
                    _ => None,
                };
                render_row(&mut out, prefixes, columns, style.as_deref(), &[]);
            },
            NewNode::List { items } => {
                if items.is_empty() || items.len() > MAX_GENERATED_CELLS {
                    return Err(invalid(format!(
                        "an inserted ODT list holds 1 to {MAX_GENERATED_CELLS} items"
                    )));
                }
                prefixes.tag(&mut out, "<", Ns::Text, "list", ">");
                for item in items {
                    xml::check_text(item, "list item text")?;
                    render_item(&mut out, prefixes, item);
                }
                prefixes.tag(&mut out, "</", Ns::Text, "list", ">");
            },
            NewNode::ListItem { text } => {
                xml::check_text(text, "list item text")?;
                render_item(&mut out, prefixes, text);
            },
            NewNode::Section { name } => {
                validate_attribute(body, Attribute::Name, Some(name))?;
                prefixes.tag(&mut out, "<", Ns::Text, "section", "");
                push_attribute(&mut out, prefixes, Ns::Text, "name", name);
                prefixes.tag(&mut out, "><", Ns::Text, "p", "/>");
                prefixes.tag(&mut out, "</", Ns::Text, "section", ">");
            },
            NewNode::Footnote { text } => self.render_note(&mut out, body, false, text, None)?,
            NewNode::Endnote { text } => self.render_note(&mut out, body, true, text, None)?,
            NewNode::FormattedNote {
                endnote,
                text,
                properties,
            } => {
                self.render_note(&mut out, body, *endnote, text, Some(properties))?;
            },
            NewNode::Annotation { text, author } => {
                comment::render(&mut out, prefixes, text, author.as_deref())?;
            },
            NewNode::Comment(_) => {
                return Err(invalid("an ODT comment is placed by its own insertion"));
            },
        }
        Ok(out)
    }

    fn table_name(&mut self, body: Body<'_>) -> String {
        let existing: HashSet<String> = body
            .nodes()
            .filter(|node| node.kind() == Kind::Table)
            .filter_map(|node| {
                node.attribute(Attribute::Name)
                    .map(|name| name.into_owned())
            })
            .collect();
        loop {
            self.generated.tables += 1;
            let name = format!("Table{}", existing.len() + self.generated.tables);
            if !existing.contains(&name) {
                return name;
            }
        }
    }
}

fn require_bound(prefixes: &Prefixes, ns: Ns) -> Result<()> {
    if prefixes.is_bound(ns) {
        Ok(())
    } else {
        Err(invalid(format!(
            "ODT content.xml does not declare the {} namespace this edit writes",
            ns.uri()
        )))
    }
}

fn check_text_style(body: Body<'_>, name: &str) -> Result<()> {
    if body.style_in_family(name, "text").is_some() {
        Ok(())
    } else {
        Err(invalid("an ODT run needs an existing character style"))
    }
}

fn check_style(body: Body<'_>, name: &str) -> Result<()> {
    if body.automatic_style(name).is_some() || body.common_style(name).is_some() {
        Ok(())
    } else {
        Err(invalid("ODT style does not exist"))
    }
}

fn validate_attribute(body: Body<'_>, attribute: Attribute, value: Option<&str>) -> Result<()> {
    let required = || invalid(format!("the ODT {attribute:?} attribute cannot be removed"));
    match attribute {
        Attribute::StyleName => {
            if let Some(value) = value {
                check_style(body, value)?;
            }
        },
        Attribute::Name => {
            let value = value.ok_or_else(required)?;
            if value.is_empty() || value.len() > 1024 {
                return Err(invalid("ODT names hold 1 to 1024 bytes"));
            }
            xml::check_text(value, "name")?;
        },
        Attribute::OutlineLevel => {
            let value = value.ok_or_else(required)?;
            if !value
                .parse::<u8>()
                .is_ok_and(|level| (1..=10).contains(&level))
            {
                return Err(invalid("ODT heading levels run from 1 to 10"));
            }
        },
        Attribute::Href => {
            let value = value.ok_or_else(required)?;
            super::check_href(value)?;
        },
        Attribute::Title | Attribute::TargetFrame => {
            if let Some(value) = value {
                xml::check_text(value, "hyperlink attribute")?;
            }
        },
        Attribute::NoteClass => {
            let value = value.ok_or_else(required)?;
            if !matches!(value, "footnote" | "endnote") {
                return Err(invalid("ODT note classes are footnote and endnote"));
            }
        },
        Attribute::ColumnsSpanned
        | Attribute::RowsSpanned
        | Attribute::ColumnsRepeated
        | Attribute::ValueType => {
            return Err(invalid(format!(
                "the ODT {attribute:?} attribute shapes the table grid and is not set directly"
            )));
        },
        Attribute::Width | Attribute::Height | Attribute::X | Attribute::Y => {
            let value = value.ok_or_else(required)?;
            check_length_text(
                value,
                "frame geometry",
                matches!(attribute, Attribute::X | Attribute::Y),
            )?;
        },
        Attribute::AnchorType => {
            let value = value.ok_or_else(required)?;
            if !matches!(value, "paragraph" | "char" | "as-char" | "page" | "frame") {
                return Err(invalid(
                    "ODT anchors are paragraph, char, as-char, page or frame",
                ));
            }
        },
        Attribute::ContinueNumbering | Attribute::IsListHeader | Attribute::Protected => {
            if let Some(value) = value {
                if !matches!(value, "true" | "false") {
                    return Err(invalid(format!(
                        "the ODT {attribute:?} attribute is true or false"
                    )));
                }
            }
        },
        Attribute::Display => {
            if let Some(value) = value {
                if !matches!(value, "true" | "none" | "condition") {
                    return Err(invalid("ODT section display is true, none or condition"));
                }
            }
        },
    }
    Ok(())
}

/// Whether a node can leave its place without breaking its container.
fn check_detachable(node: Node<'_>) -> Result<()> {
    match node.kind() {
        Kind::Body => Err(invalid("the ODT body cannot be removed or moved")),
        Kind::Cell | Kind::CoveredCell => Err(invalid(
            "ODT table cells keep the table grid: remove or move the row instead",
        )),
        Kind::Row if table::rows::merged(node) => Err(invalid(
            "unmerge the cells in this ODT row before moving or swapping it",
        )),
        _ => Ok(()),
    }
}

/// The end marker that closes a range bookmark or annotation.
fn end_marker(node: Node<'_>) -> Option<Range<usize>> {
    let prefixes = node.body().prefixes();
    let (ns, end_local, name_ns) = match node.kind() {
        Kind::Bookmark => {
            let tag_name = xml::tag_name(node.start_tag());
            if !prefixes.is(tag_name.as_bytes(), Ns::Text, "bookmark-start") {
                return None;
            }
            (Ns::Text, "bookmark-end", Ns::Text)
        },
        Kind::Annotation if !node.body().has_rebound_prefixes() => {
            return node.comment_end().map(|(_, range)| range);
        },
        Kind::Annotation => (Ns::Office, "annotation-end", Ns::Office),
        _ => return None,
    };
    let name = node.raw_attribute(name_ns, "name")?;
    let content = node.body().content();
    let mut needle = String::from("<");
    needle.push_str(prefixes.prefix(ns));
    needle.push(':');
    needle.push_str(end_local);
    let mut cursor = node.range().end;
    while let Some(found) = content[cursor..].find(&needle) {
        let start = cursor + found;
        let end = xml::tag_end(content.as_bytes(), start)?;
        let tag = &content[start..end];
        if xml::tag_name(tag).len() + 1 == needle.len()
            && xml::attributes(tag).any(|(attr, value)| {
                prefixes.is(attr.as_bytes(), name_ns, "name") && xml::unescape(value) == name
            })
        {
            return Some(start..end);
        }
        cursor = end;
    }
    None
}

fn child_of<'a>(body: Body<'a>, parent: Node<'a>, anchor: NodeId) -> Result<Node<'a>> {
    let anchor = node(body, anchor)?;
    if anchor.parent().map(Node::id) == Some(parent.id()) {
        Ok(anchor)
    } else {
        Err(invalid(
            "an ODT placement anchor must be a child of the insertion parent",
        ))
    }
}

/// Where content inserted first goes; `None` for an empty element.
fn first_offset(parent: Node<'_>) -> Option<usize> {
    if parent.is_empty_element() {
        return None;
    }
    if parent.kind().holds_runs() {
        return Some(parent.content_range().start);
    }
    if parent.kind() == Kind::Body
        && let Some(first) = parent.body().tree().indexes.first()
    {
        return Some(parent.children().next().map_or(first.start as usize, |n| {
            (first.start as usize).min(n.block_range().start)
        }));
    }
    match parent.children().next() {
        Some(child) => Some(child.block_range().start),
        None => last_offset(parent),
    }
}

/// Where content inserted last goes; `None` for an empty element.
fn last_offset(parent: Node<'_>) -> Option<usize> {
    if parent.is_empty_element() {
        return None;
    }
    if parent.kind().holds_runs() {
        return Some(parent.content_range().end);
    }
    if let Some(last) = parent.children().last() {
        let mut end = last.block_range().end;
        if parent.kind() == Kind::Body
            && let Some(index) = parent.body().tree().indexes.last()
        {
            end = end.max(index.end as usize);
        }
        return Some(end);
    }
    if matches!(parent.kind(), Kind::Footnote | Kind::Endnote) {
        let prefixes = parent.body().prefixes();
        let content = parent.content_range();
        let xml = &parent.body().content()[content.clone()];
        let mut needle = String::from("</");
        needle.push_str(prefixes.prefix(Ns::Text));
        needle.push_str(":note-body>");
        return xml.rfind(&needle).map(|offset| content.start + offset);
    }
    Some(parent.content_range().end)
}

/// The columns a table's first row spans.
fn table_columns(table: Node<'_>) -> usize {
    let Some(row) = table.children().find(|child| child.kind() == Kind::Row) else {
        return 0;
    };
    row.children()
        .filter(|cell| matches!(cell.kind(), Kind::Cell | Kind::CoveredCell))
        .map(|cell| {
            cell.attribute(Attribute::ColumnsRepeated)
                .and_then(|repeat| repeat.parse::<usize>().ok())
                .unwrap_or(1)
                .max(1)
        })
        .fold(0usize, usize::saturating_add)
}

#[inline(never)]
fn push_attribute(out: &mut String, prefixes: &Prefixes, ns: Ns, local: &str, value: &str) {
    out.push(' ');
    prefixes.push_name(out, ns, local);
    out.push_str("=\"");
    xml::escape_into(out, value);
    out.push('"');
}

/// Finish an open start tag with `content` and the end tag, or as an empty
/// element when `content` writes nothing.
#[inline(never)]
fn close_element(
    out: &mut String,
    prefixes: &Prefixes,
    ns: Ns,
    local: &str,
    content: &mut dyn FnMut(&mut String),
) {
    let mark = out.len();
    out.push('>');
    let body_start = out.len();
    content(out);
    if out.len() == body_start {
        out.truncate(mark);
        out.push_str("/>");
    } else {
        prefixes.tag(out, "</", ns, local, ">");
    }
}

fn render_paragraph(out: &mut String, prefixes: &Prefixes, style: Option<&str>, text: &str) {
    prefixes.tag(out, "<", Ns::Text, "p", "");
    if let Some(style) = style {
        push_attribute(out, prefixes, Ns::Text, "style-name", style);
    }
    close_element(out, prefixes, Ns::Text, "p", &mut |out| {
        xml::encode_text(out, prefixes, text);
    });
}

/// [`render_paragraph`] with the elements a text set keeps.
fn render_kept_paragraph(
    out: &mut String,
    prefixes: &Prefixes,
    style: Option<&str>,
    content: &str,
    text: &str,
    kept: &[Kept],
) {
    prefixes.tag(out, "<", Ns::Text, "p", "");
    if let Some(style) = style {
        push_attribute(out, prefixes, Ns::Text, "style-name", style);
    }
    close_element(out, prefixes, Ns::Text, "p", &mut |out| {
        super::kept::encode(out, prefixes, content, text, kept);
    });
}

fn render_item(out: &mut String, prefixes: &Prefixes, text: &str) {
    prefixes.tag(out, "<", Ns::Text, "list-item", ">");
    render_paragraph(out, prefixes, None, text);
    prefixes.tag(out, "</", Ns::Text, "list-item", ">");
}

fn render_row(
    out: &mut String,
    prefixes: &Prefixes,
    columns: usize,
    style: Option<&str>,
    covered: &[bool],
) {
    prefixes.tag(out, "<", Ns::Table, "table-row", "");
    if let Some(name) = style {
        push_attribute(out, prefixes, Ns::Table, "style-name", name);
    }
    out.push('>');
    for column in 0..columns {
        if covered.get(column) == Some(&true) {
            prefixes.tag(out, "<", Ns::Table, "covered-table-cell", "/>");
            continue;
        }
        prefixes.tag(out, "<", Ns::Table, "table-cell", "");
        push_attribute(out, prefixes, Ns::Office, "value-type", "string");
        prefixes.tag(out, "><", Ns::Text, "p", "/>");
        prefixes.tag(out, "</", Ns::Table, "table-cell", ">");
    }
    prefixes.tag(out, "</", Ns::Table, "table-row", ">");
}

/// Rebuild a start tag with single spaces and double quotes, so a tag from
/// a pretty-printed producer is compact authored markup.
fn normalize_tag(tag: &str) -> String {
    compact_tag(tag, false)
}

// Only the separators of a producer tag must be compact. Level edits
// can retain the original delimiters and entity spellings of each value.
#[inline(never)]
fn compact_tag(tag: &str, preserve_values: bool) -> String {
    let empty = tag.trim_end().ends_with("/>");
    let mut out = String::with_capacity(tag.len());
    out.push('<');
    out.push_str(xml::tag_name(tag));
    for (name, value) in xml::attributes(tag) {
        out.push(' ');
        out.push_str(name);
        if preserve_values {
            let start = value.as_ptr() as usize - tag.as_ptr() as usize;
            out.push('=');
            out.push_str(&tag[start - 1..start + value.len() + 1]);
            continue;
        }
        out.push_str("=\"");
        if value.contains('"') {
            xml::escape_into(&mut out, &xml::unescape(value));
        } else {
            out.push_str(value);
        }
        out.push('"');
    }
    out.push_str(if empty { "/>" } else { ">" });
    out
}

/// Apply attribute changes to a normalized start tag.
fn rewrite_tag(tag: &str, prefixes: &Prefixes, changes: &[(Ns, &str, Option<String>)]) -> String {
    apply_attributes(normalize_tag(tag), prefixes, changes)
}

fn apply_attributes(
    mut out: String,
    prefixes: &Prefixes,
    changes: &[(Ns, &str, Option<String>)],
) -> String {
    for &(ns, local, ref value) in changes {
        apply_attribute(&mut out, prefixes, ns, local, value.as_deref());
    }
    out
}

#[inline(never)]
fn apply_attribute(
    out: &mut String,
    prefixes: &Prefixes,
    ns: Ns,
    local: &str,
    value: Option<&str>,
) {
    // An inherited prefix and a local alias can name the same attribute.
    // Keep its spelling on replacement and use the preferred prefix on insert.
    let existing = xml::attributes(out)
        .find(|(key, _)| prefixes.is(key.as_bytes(), ns, local))
        .and_then(|(key, _)| xml::attribute_span(out, key));
    match (existing, value) {
        (Some((_, range)), Some(value)) => {
            let mut escaped = String::new();
            xml::escape_into(&mut escaped, value);
            out.replace_range(range, &escaped);
        },
        (Some((whole, _)), None) => out.replace_range(whole.start - 1..whole.end, ""),
        (None, Some(value)) => {
            let close = out.len() - if out.ends_with("/>") { 2 } else { 1 };
            let mut pair = String::new();
            push_attribute(&mut pair, prefixes, ns, local, value);
            out.insert_str(close, &pair);
        },
        (None, None) => {},
    }
}

/// The open form of a start tag (`<x a="b">` for `<x a="b"/>`).
fn open_form(tag: &str) -> String {
    match tag.strip_suffix("/>") {
        Some(open) => format!("{open}>"),
        None => tag.to_owned(),
    }
}

fn end_tag(tag: &str) -> String {
    format!("</{}>", xml::tag_name(tag))
}

/// The direct child elements of `content` with their ranges (relative).
fn direct_children(content: &str) -> Result<Vec<(String, Range<usize>)>> {
    let mut out = Vec::new();
    let offsets = crate::core::private::XmlOffsets::new(content);
    let mut reader = Reader::from_str(content);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = false;
    let mut depth = 0usize;
    let mut open: Option<(String, usize)> = None;
    loop {
        let start = offsets.position(reader.buffer_position())?;
        let Ok(event) = reader.read_event() else {
            break;
        };
        let end = offsets.position(reader.buffer_position())?;
        match event {
            Event::Start(tag) => {
                if depth == 0 {
                    open = Some((
                        String::from_utf8_lossy(tag.name().as_ref()).into_owned(),
                        start,
                    ));
                }
                depth += 1;
            },
            Event::Empty(tag) => {
                if depth == 0 {
                    out.push((
                        String::from_utf8_lossy(tag.name().as_ref()).into_owned(),
                        start..end,
                    ));
                }
            },
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    if let Some((name, begin)) = open.take() {
                        out.push((name, begin..end));
                    }
                }
            },
            Event::Eof => break,
            _ => {},
        }
    }
    Ok(out)
}

/// The family of a derived automatic style.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
enum StyleFamily {
    Text,
    Paragraph,
    AppendedParagraph,
}

/// Derived automatic styles, deduplicated by base and edit.
#[derive(Debug, Default)]
struct StyleAllocator {
    keys: std::collections::HashMap<String, String>,
    lists: numbering::Lists,
    table_bytes: usize,
    data_names: Option<HashSet<usize>>,
    shared: bool,
    definitions: Vec<String>,
    counter: usize,
    run_counter: usize,
}

impl StyleAllocator {
    // The declaration has an empty style:name until the name is reserved.
    // On a flat projection, repeated commits can reuse a prior generated
    // declaration only if every byte except the name matches.
    fn register(
        &mut self,
        body: Body<'_>,
        key: String,
        prefix: &str,
        mut definition: String,
    ) -> Result<String> {
        let attr = format!("{}:name", body.prefixes().prefix(Ns::Style));
        let (_, slot) = xml::attribute_span(&definition, &attr)
            .ok_or_else(|| invalid("missing ODT style name"))?;
        let name = loop {
            self.counter += 1;
            let name = format!("litchi_{prefix}{}", self.counter);
            if let Some(style) = body.automatic_style(&name) {
                if self.shared
                    && style
                        .xml()
                        .strip_prefix(&definition[..slot.start])
                        .and_then(|tail| tail.strip_prefix(&name))
                        == Some(&definition[slot.end..])
                {
                    break name;
                }
            } else if body.common_style(&name).is_none() {
                definition.replace_range(slot, &name);
                if prefix == table::STYLE_PREFIX {
                    self.table_bytes = self.table_bytes.saturating_add(definition.len());
                    if self.table_bytes > MAX_PACKAGE_BYTES {
                        return Err(table::invalid("ODT table styles exceed package size"));
                    }
                }
                self.definitions.push(definition);
                break name;
            }
        };
        self.keys.insert(key, name.clone());
        Ok(name)
    }

    fn derive(
        &mut self,
        body: Body<'_>,
        family: StyleFamily,
        base: Option<&str>,
        text: Option<&TextPropertyUpdate>,
        paragraph: Option<&ParagraphPropertyUpdate>,
    ) -> Result<String> {
        let prefixes = body.prefixes();
        let paragraph_changes = paragraph
            .map(ParagraphPropertyUpdate::attributes)
            .unwrap_or_default();
        let tabs = paragraph.and_then(|paragraph| paragraph.tab_stops_xml(prefixes));
        let (family_name, prefix) = match family {
            StyleFamily::Text => ("text", "T"),
            StyleFamily::Paragraph | StyleFamily::AppendedParagraph => ("paragraph", "P"),
        };
        let text_changes = text
            .map(|value| value.derived_attributes(body, family_name, base))
            .unwrap_or_default();
        // Key the edit by the exact property markup, also used verbatim
        // below when the base is a common style or absent.
        let mut key = format!("{family_name}|{base:?}|");
        let start = key.len();
        if !paragraph_changes.is_empty() || tabs.is_some() {
            push_paragraph_properties(&mut key, prefixes, &paragraph_changes, tabs.as_deref());
        }
        if !text_changes.is_empty() {
            push_property(&mut key, prefixes, "text-properties", &text_changes);
        }
        if let Some(name) = self.keys.get(&key) {
            return Ok(name.clone());
        }
        let automatic = base
            .and_then(|name| body.family_style(&body.tree().automatic_names, name, family_name));
        let definition = match automatic {
            Some(style) => clone_style(
                style,
                prefixes,
                &text_changes,
                &paragraph_changes,
                tabs.as_deref(),
            )?,
            None => {
                let mut out = String::from("<");
                prefixes.push_name(&mut out, Ns::Style, "style");
                push_attribute(&mut out, prefixes, Ns::Style, "name", "");
                push_attribute(&mut out, prefixes, Ns::Style, "family", family_name);
                if let Some(base) = base {
                    if body
                        .family_style(&body.tree().common_names, base, family_name)
                        .is_some()
                    {
                        push_attribute(&mut out, prefixes, Ns::Style, "parent-style-name", base);
                    }
                }
                out.push('>');
                out.push_str(&key[start..]);
                prefixes.tag(&mut out, "</", Ns::Style, "style", ">");
                out
            },
        };
        let mut definition = definition;
        if paragraph.is_some() {
            layout::declare(&mut definition, prefixes);
        }
        if self.shared && family == StyleFamily::AppendedParagraph {
            return self.register_flat_paragraph(body, definition);
        }
        self.register(body, key, prefix, definition)
    }
}

fn push_property(
    out: &mut String,
    prefixes: &Prefixes,
    local: &str,
    attributes: &[(Ns, &'static str, String)],
) {
    prefixes.tag(out, "<", Ns::Style, local, "");
    for (ns, name, value) in attributes {
        push_attribute(out, prefixes, *ns, name, value);
    }
    out.push_str("/>");
}

/// A `style:paragraph-properties` element with `attributes` and, when
/// given, the `style:tab-stops` child `tabs`.
fn push_paragraph_properties(
    out: &mut String,
    prefixes: &Prefixes,
    attributes: &[(Ns, &'static str, String)],
    tabs: Option<&str>,
) {
    let Some(tabs) = tabs else {
        push_property(out, prefixes, "paragraph-properties", attributes);
        return;
    };
    prefixes.tag(out, "<", Ns::Style, "paragraph-properties", "");
    for (ns, name, value) in attributes {
        push_attribute(out, prefixes, *ns, name, value);
    }
    out.push('>');
    out.push_str(tabs);
    prefixes.tag(out, "</", Ns::Style, "paragraph-properties", ">");
}

/// Copy an automatic style with changed properties, leaving the name
/// empty for [`StyleAllocator::register`]. The
/// copy is rebuilt from its tags, so it is compact whatever the source
/// formatting. `tabs`, when given, replaces the paragraph properties'
/// `style:tab-stops`.
fn clone_style(
    style: Style<'_>,
    prefixes: &Prefixes,
    text: &[(Ns, &'static str, String)],
    paragraph: &[(Ns, &'static str, String)],
    tabs: Option<&str>,
) -> Result<String> {
    style
        .source()
        .1
        .tags
        .check(style.data().start as usize, style.data().end as usize)?;
    if tabs.is_some() {
        style.tab_range()?;
    }
    let source = style.xml();
    let offsets = crate::core::private::XmlOffsets::new(source);
    let mut reader = Reader::from_str(source);
    reader.config_mut().trim_text(false);
    reader.config_mut().check_end_names = false;
    let mut out = String::with_capacity(source.len() + 128);
    let mut depth = 0usize;
    let mut seen_text = false;
    // A declaration that has paragraph properties has them rewritten in
    // place; only one without gains a new element (the copy used to gain a
    // second `style:paragraph-properties` as well).
    let mut seen_paragraph = style.data().paragraph.is_some();
    let paragraph_wanted = !paragraph.is_empty() || tabs.is_some();
    // The tab stops still to write, and the depth of the open paragraph
    // properties' children; a source `style:tab-stops` there is skipped.
    let mut tabs_pending = tabs;
    let mut paragraph_children: Option<usize> = None;
    let mut skip = 0usize;
    let changes = |list: &[(Ns, &'static str, String)]| -> Vec<(Ns, &'static str, Option<String>)> {
        list.iter()
            .map(|(ns, local, value)| (*ns, *local, Some(value.clone())))
            .collect()
    };
    loop {
        let start = offsets.position(reader.buffer_position())?;
        let Ok(event) = reader.read_event() else {
            break;
        };
        let end = offsets.position(reader.buffer_position())?;
        let raw = source
            .get(start..end)
            .ok_or_else(|| Error::InvalidFormat("invalid ODT style range".into()))?;
        if skip > 0 {
            match event {
                Event::Start(_) => skip += 1,
                Event::End(_) => skip -= 1,
                _ => {},
            }
            continue;
        }
        match event {
            Event::Start(_) | Event::Empty(_) => {
                let empty = matches!(event, Event::Empty(_));
                let raw = if xml::tag_name_local(xml::tag_name(raw).as_bytes()) == b"tab-stop" {
                    raw
                } else {
                    prefixes
                        .tags
                        .get(style.data().start as usize + start)
                        .unwrap_or(raw)
                };
                let tag_name = xml::tag_name(raw);
                if paragraph_children == Some(depth)
                    && tabs_pending.is_some()
                    && prefixes.is(tag_name.as_bytes(), Ns::Style, "tab-stops")
                {
                    out.push_str(tabs_pending.take().unwrap_or_default());
                    if !empty {
                        skip = 1;
                    }
                    continue;
                }
                let tag = if depth == 0 {
                    let renamed =
                        rewrite_tag(raw, prefixes, &[(Ns::Style, "name", Some(String::new()))]);
                    if empty && (!text.is_empty() || paragraph_wanted) {
                        // Grow the empty declaration to hold properties.
                        out.push_str(&open_form(&renamed));
                        if paragraph_wanted {
                            push_paragraph_properties(&mut out, prefixes, paragraph, tabs);
                        }
                        if !text.is_empty() {
                            push_property(&mut out, prefixes, "text-properties", text);
                        }
                        out.push_str(&end_tag(&renamed));
                        break;
                    }
                    renamed
                } else if depth == 1
                    && prefixes.is(tag_name.as_bytes(), Ns::Style, "text-properties")
                {
                    seen_text = true;
                    rewrite_tag(raw, prefixes, &named::property_changes(text))
                } else if depth == 1
                    && prefixes.is(tag_name.as_bytes(), Ns::Style, "paragraph-properties")
                {
                    let mut attributes = changes(paragraph);
                    if paragraph.iter().any(|(_, k, _)| *k == "writing-mode") {
                        attributes.push((Ns::Style, "writing-mode-automatic", None));
                    }
                    let rewritten = edges::rewrite(raw, prefixes, attributes);
                    if empty && tabs_pending.is_some() {
                        // Grow the empty properties to hold the tab stops.
                        out.push_str(&open_form(&rewritten));
                        out.push_str(tabs_pending.take().unwrap_or_default());
                        out.push_str(&end_tag(&rewritten));
                        continue;
                    }
                    if !empty {
                        paragraph_children = Some(2);
                    }
                    rewritten
                } else {
                    normalize_tag(raw)
                };
                if depth == 0 && !seen_paragraph && paragraph_wanted {
                    out.push_str(&tag);
                    push_paragraph_properties(&mut out, prefixes, paragraph, tabs_pending.take());
                    seen_paragraph = true;
                } else {
                    out.push_str(&tag);
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if paragraph_children == Some(depth) {
                    // The paragraph properties close: write tab stops the
                    // source did not declare.
                    if let Some(tabs) = tabs_pending.take() {
                        out.push_str(tabs);
                    }
                    paragraph_children = None;
                }
                depth = depth.saturating_sub(1);
                if depth == 0 && !seen_text && !text.is_empty() {
                    push_property(&mut out, prefixes, "text-properties", text);
                }
                out.push_str(raw.trim());
                if depth == 0 {
                    break;
                }
            },
            Event::Text(text_event) => {
                if !text_event.iter().all(u8::is_ascii_whitespace) {
                    out.push_str(raw);
                }
            },
            Event::Eof => break,
            _ => out.push_str(raw),
        }
    }
    Ok(out)
}

/// One splice of a source part.
#[derive(Debug)]
struct Splice {
    range: Range<usize>,
    bytes: String,
    /// The replacement is exactly one start tag.
    start_tag: bool,
}

/// Compile and publish `edits` against `document`, returning the new package
/// bytes, or `None` when the edits change nothing.
pub(crate) fn apply(document: &Document, edits: BodyEdits) -> Result<Option<Vec<u8>>> {
    let body = document.body()?;
    let content = body.content();
    let mut edits = edits;
    edits.publish_regions(body)?;
    edits.declare_list_fonts(body)?;
    let mut splices = std::mem::take(&mut edits.ruby_edits);
    let ruby_changed = !splices.is_empty();
    splices.append(&mut edits.control_edits);
    if edits.generated.comment_extension {
        comment::bind_extension(body, &mut splices);
    }
    splices.append(&mut edits.flat_page);
    if edits.grid.is_none() {
        edits.refresh_results(body, &[], false)?;
    }
    edits.expand_cells(body)?;
    let mut moves = comment::structure::Moves::default();
    let mut copied_results = Vec::new();
    let merges: Vec<_> = edits
        .nodes
        .iter()
        .filter_map(|(&id, edit)| edit.update_merges.then_some(NodeId(id)))
        .collect();
    let mut copies = if edits.grid.is_some() || !merges.is_empty() {
        table::copies::Copies::new(XmlSourcePart::load(
            document.transaction_package(),
            crate::constants::ODF_CONTENT,
        )?)
    } else {
        table::copies::Copies::default()
    };
    if let Some((table, parent, action)) = edits.grid {
        table::grid::apply(
            &mut edits,
            node(body, table)?,
            parent,
            action,
            &mut copies,
            &mut splices,
            &mut moves,
        )?;
    }
    for id in merges {
        table::rows::repair(
            node(body, id)?,
            &mut edits.nodes,
            &mut edits.inserts,
            &mut copies,
            &mut splices,
            &mut moves,
        )?;
    }
    let node_edits = std::mem::take(&mut edits.nodes);
    for (id, edit) in &node_edits {
        let target = node(body, NodeId(*id))?;
        // Grid fragments already include formula changes in nested tables.
        if edit.formula_edit()
            && let Some((table, _, _)) = edits.grid
            && node(body, table)?.range().contains(&target.range().start)
        {
            continue;
        }
        if edit.update_headers {
            table::headers(target, &node_edits, &mut splices)?;
        }
        let expansion = edits.expansions.remove(id);
        let first = splices.len();
        node_splices(
            body,
            target,
            edit,
            expansion.as_deref(),
            &mut edits.styles,
            if edit.copied_result {
                &mut copied_results
            } else {
                &mut splices
            },
            &mut moves,
        )?;
        if let Some(label) = &edit.numbering {
            numbering::wrap(target, &label.open, &mut splices, first);
        }
    }
    for (id, fragments) in std::mem::take(&mut edits.expansions) {
        let target = node(body, NodeId(id))?;
        node_splices(
            body,
            target,
            &NodeEdit::default(),
            Some(&fragments),
            &mut edits.styles,
            &mut splices,
            &mut moves,
        )?;
    }
    for (offset, fragments) in &edits.inserts {
        if fragments.is_empty() {
            continue;
        }
        let mut bytes = String::new();
        for fragment in fragments {
            push_fragment(&mut bytes, content, fragment, &mut moves, splices.len());
        }
        splices.push(Splice {
            range: *offset..*offset,
            bytes,
            start_tag: false,
        });
    }
    moves.repair(body, &node_edits, &mut splices, copied_results)?;
    for marker in &edits.marker_removals {
        splices.push(Splice {
            range: marker.clone(),
            bytes: String::new(),
            start_tag: false,
        });
    }
    for (range, bytes) in std::mem::take(&mut edits.fields) {
        splices.push(Splice {
            range,
            bytes,
            start_tag: false,
        });
    }
    if !edits.styles.definitions.is_empty() {
        let definitions = edits.styles.definitions.concat();
        let splice = automatic_splice(body, definitions);
        // Both source tags came from the same flat element. Apply the same
        // insertion (or expansion of an empty tag) before indexing the commit.
        if edits.styles.shared
            && let Some(range) = &body.tree().shared_automatic
        {
            edits.regions.push((
                range.start as usize..range.end as usize,
                splice.bytes.clone(),
            ));
        }
        label_fonts::insert(&mut splices, splice);
    }
    splices.retain(|splice| content[splice.range.clone()] != splice.bytes);
    list_ids::link(body, &mut splices);
    // Insertions at one offset were merged; distinct splices must not overlap.
    named::sort_splices(&mut splices);
    for pair in splices.windows(2) {
        let (left, right) = (&pair[0], &pair[1]);
        if right.range.start < left.range.end
            || (left.range.is_empty()
                && right.range.is_empty()
                && left.range.start == right.range.start)
        {
            return Err(invalid("ODT body edits compiled to overlapping splices"));
        }
    }
    if ruby_changed {
        ruby::validate_output(content, &splices)?;
    }
    let package = document.transaction_package();
    let mut publications = Vec::new();
    if !splices.is_empty() || !edits.reviews.is_empty() {
        let part = match copies.source() {
            Some(part) => part,
            None => XmlSourcePart::load(package, crate::constants::ODF_CONTENT)?,
        };
        if part.bytes() != content.as_bytes() {
            return Err(invalid(
                "ODT content.xml changed between indexing and publication",
            ));
        }
        let mut publication = XmlSplicePublication::new(part.clone());
        let candidate = if edits.named_inserts.is_empty()
            && edits.named_splices.is_empty()
            && edits.regions.is_empty()
            && edits.metadata.is_empty()
            && match &edits.pictures {
                Some(media) => !media.objects.is_empty(),
                None => {
                    !edits.reviews.is_empty()
                        || edits.grid.is_some()
                        || node_edits.values().any(layout::changes_layout)
                },
            } {
            review::candidate(content, &splices, &edits.reviews)
        } else {
            None
        };
        if let Some(xml) = &candidate
            && !edits.reviews.is_empty()
        {
            for splice in splices {
                edits
                    .reviews
                    .push((splice.range.clone(), copies.fragment(splice)?));
            }
            let bytes = review::publish(package, part, xml, &edits.reviews)?;
            return drawing::publish(edits.pictures, bytes).map(Some);
        }
        for splice in splices {
            let source = &content.as_bytes()[splice.range.clone()];
            let proof = part.checked_range(splice.range.clone(), source)?;
            publication.replace(proof, copies.fragment(splice)?)?;
        }
        for (range, fragment) in edits.reviews {
            let expected = &content.as_bytes()[range.clone()];
            publication.replace(part.checked_range(range, expected)?, fragment)?;
        }
        if let Some(candidate) = candidate {
            let bytes = litchi_odf_common::package::edit::replace_content_xml_spliced(
                package,
                &candidate,
                publication,
            )?;
            if bytes.len() > MAX_PACKAGE_BYTES {
                return Err(invalid("edited ODT exceeds the package limit"));
            }
            return drawing::publish(edits.pictures, bytes).map(Some);
        }
        publications.push(publication);
    }
    if !edits.named_inserts.is_empty() {
        label_fonts::insert(
            &mut edits.named_splices,
            named::insert(body, edits.named_inserts)?,
        );
    }
    if !edits.regions.is_empty() || !edits.named_splices.is_empty() {
        let named_only =
            publications.is_empty() && edits.regions.is_empty() && edits.metadata.is_empty();
        for (range, bytes) in edits.regions {
            edits.named_splices.push(Splice {
                range,
                bytes,
                start_tag: false,
            });
        }
        let publication = named::publication(document, body, edits.named_splices)?;
        if named_only {
            let bytes =
                litchi_odf_common::package::edit::replace_styles_xml_spliced(package, publication)?;
            if bytes.len() > MAX_PACKAGE_BYTES {
                return Err(invalid("ODT style edit exceeds the package limit"));
            }
            return Ok(Some(bytes));
        }
        publications.push(publication);
    }
    // A package without meta.xml (OTH and ODM builders write none) gains
    // one after the content splices.
    let mut create_meta = false;
    if !edits.metadata.is_empty() {
        match metadata_publication(document, &edits.metadata)? {
            Publication::Splices(publication) => publications.push(publication),
            Publication::MissingPart => create_meta = true,
            _ => {},
        }
    }
    let rebuilt = if publications.is_empty() {
        None
    } else {
        Some(crate::core::rebuild_package_with_xml_splices(
            package,
            publications,
            MAX_PACKAGE_BYTES,
        )?)
    };
    let rebuilt = rebuilt
        .map(|bytes| drawing::publish(edits.pictures, bytes))
        .transpose()?;
    if !create_meta {
        return Ok(rebuilt);
    }
    let reopened;
    let base = match rebuilt {
        Some(ref bytes) => {
            reopened = crate::core::OwnedPackage::from_bytes(bytes.clone())?;
            &reopened
        },
        None => package,
    };
    let created = edits
        .metadata
        .created_package(base)
        .map_err(metadata_error)?;
    Ok(created.or(rebuilt))
}

fn automatic_splice(body: Body<'_>, definitions: String) -> Splice {
    let content = body.content();
    let prefixes = body.prefixes();
    let o = prefixes.prefix(Ns::Office);
    match body.tree().automatic_insert {
        AutomaticInsert::Before(offset) => Splice {
            range: offset as usize..offset as usize,
            bytes: definitions,
            start_tag: false,
        },
        AutomaticInsert::Expand(start, end) => {
            let tag = &content[start as usize..end as usize];
            Splice {
                range: start as usize..end as usize,
                bytes: format!(
                    "{}{definitions}{}",
                    open_form(&normalize_tag(tag)),
                    end_tag(tag)
                ),
                start_tag: false,
            }
        },
        AutomaticInsert::Create(offset) => Splice {
            range: offset as usize..offset as usize,
            bytes: format!("<{o}:automatic-styles>{definitions}</{o}:automatic-styles>"),
            start_tag: false,
        },
    }
}

fn classify(bytes: String, start_tag: bool) -> Result<AuthoredXmlFragment> {
    if bytes.is_empty() {
        Ok(AuthoredXmlFragment::deletion())
    } else if (start_tag || bytes.starts_with("</")) && bytes.contains("><") {
        let mut boundary = AuthoredXmlFragment::deletion();
        for tag in bytes.split_inclusive('>') {
            let start = !tag.starts_with("</") && !tag.ends_with("/>");
            boundary.append(classify(tag.to_owned(), start)?);
        }
        Ok(boundary)
    } else if start_tag {
        AuthoredXmlFragment::start_tag(bytes.into_bytes())
    } else if bytes.starts_with("</") {
        AuthoredXmlFragment::end_tag(bytes.into_bytes())
    } else if bytes.starts_with('<') {
        AuthoredXmlFragment::markup(bytes.into_bytes())
    } else {
        AuthoredXmlFragment::text(bytes.into_bytes())
    }
}

fn push_fragment(
    out: &mut String,
    content: &str,
    fragment: &Fragment,
    moves: &mut comment::structure::Moves,
    index: usize,
) {
    match fragment {
        Fragment::Markup(markup) | Fragment::Row(markup) => out.push_str(markup),
        Fragment::Copy(range, _) => {
            moves.copied(range, index, out.len());
            out.push_str(&content[range.clone()]);
        },
    }
}

/// The splices one node edit compiles to.
fn node_splices(
    body: Body<'_>,
    target: Node<'_>,
    edit: &NodeEdit,
    expansion: Option<&[Fragment]>,
    styles: &mut StyleAllocator,
    out: &mut Vec<Splice>,
    moves: &mut comment::structure::Moves,
) -> Result<()> {
    let content = body.content();
    let prefixes = body.prefixes();
    match &edit.replacement {
        Some(Replacement::Remove) => {
            moves.removed(target.block_range());
            out.push(Splice {
                range: target.block_range(),
                bytes: String::new(),
                start_tag: false,
            });
            return Ok(());
        },
        Some(Replacement::Bytes(range, _)) => {
            moves.copied(range, out.len(), 0);
            out.push(Splice {
                range: target.block_range(),
                bytes: content[range.clone()].to_owned(),
                start_tag: false,
            });
            return Ok(());
        },
        None => {},
    }
    let kind = target.kind();
    let mut changes: Vec<(Ns, &str, Option<String>)> = edit
        .attributes
        .iter()
        .map(|(ns, local, value)| (*ns, *local, value.clone()))
        .collect();
    if !edit.table.is_empty() || edit.cell_value.is_some() {
        table::format(target, edit, styles, &mut changes, out)?;
    }
    let formatting = edit.text_properties.is_some() || edit.paragraph_properties.is_some();
    let new_style = if formatting {
        let base = target.style_name();
        let pending = changes
            .iter()
            .find(|(ns, local, _)| *ns == Ns::Text && *local == "style-name")
            .map(|(_, _, value)| value.clone());
        let base = match pending {
            Some(value) => value,
            None => base.map(std::borrow::Cow::into_owned),
        };
        let family = if matches!(kind, Kind::Paragraph | Kind::Heading) {
            StyleFamily::Paragraph
        } else {
            StyleFamily::Text
        };
        Some(styles.derive(
            body,
            family,
            base.as_deref(),
            edit.text_properties.as_ref(),
            edit.paragraph_properties.as_ref(),
        )?)
    } else if kind == Kind::Text {
        // A style reference is the only attribute of a plain text run.
        changes.pop().and_then(|(_, _, value)| value)
    } else {
        None
    };
    if kind == Kind::Text {
        let inner = match &edit.text {
            Some(text) => {
                let mut encoded = String::new();
                xml::encode_text(&mut encoded, prefixes, text);
                encoded
            },
            None => {
                let raw = &content[target.range()];
                if raw.bytes().all(|b| b.is_ascii_whitespace()) {
                    let mut encoded = String::new();
                    xml::encode_text(&mut encoded, prefixes, raw);
                    encoded
                } else {
                    raw.to_owned()
                }
            },
        };
        let bytes = match &new_style {
            Some(style) => {
                let mut wrapped = String::from("<");
                prefixes.push_name(&mut wrapped, Ns::Text, "span");
                push_attribute(&mut wrapped, prefixes, Ns::Text, "style-name", style);
                wrapped.push('>');
                wrapped.push_str(&inner);
                prefixes.tag(&mut wrapped, "</", Ns::Text, "span", ">");
                wrapped
            },
            None if inner.contains('<') => {
                let mut wrapped = String::from("<");
                prefixes.push_name(&mut wrapped, Ns::Text, "span");
                wrapped.push('>');
                wrapped.push_str(&inner);
                prefixes.tag(&mut wrapped, "</", Ns::Text, "span", ">");
                wrapped
            },
            None => inner,
        };
        out.push(Splice {
            range: target.range(),
            bytes,
            start_tag: false,
        });
        return Ok(());
    }
    if let Some(style) = &new_style {
        let (ns, local) = Attribute::StyleName
            .qualified(kind)
            .unwrap_or((Ns::Text, "style-name"));
        changes.retain(|(held_ns, held_local, _)| !(*held_ns == ns && *held_local == local));
        changes.push((ns, local, Some(style.clone())));
    }
    if let Some(value) = &edit.cell_value {
        value.attributes(&mut changes);
    }
    if edit.stale {
        for &local in value::VALUE_ATTRIBUTES {
            changes.push((Ns::Office, local, None));
        }
    } else if kind == Kind::Cell
        && edit.cell_value.is_none()
        && (edit.text.is_some() || edit.cell_label)
    {
        changes.push((Ns::Office, "value-type", Some("string".to_owned())));
        changes.push((Ns::Office, "currency", None));
        for &local in value::VALUE_ATTRIBUTES {
            changes.push((Ns::Office, local, None));
        }
        changes.push((Ns::Table, "formula", None));
    }
    let original = target.start_tag();
    let mut tag = if let Some(update) = edit.comment.as_deref() {
        if edit.text.is_none() {
            return comment::splices(target, update, out);
        }
        comment::tag(target, update.done)
    } else if changes.is_empty() {
        normalize_tag(original)
    } else if kind == Kind::Hyperlink
        && let Some(prefix) = target.href_prefix()
        && prefix != prefixes.prefix(Ns::Xlink)
    {
        rewrite_tag(original, &prefixes.with_xlink(prefix), &changes)
    } else if edit.shifted_formula {
        apply_attributes(compact_tag(original, true), prefixes, &changes)
    } else {
        rewrite_tag(original, prefixes, &changes)
    };
    if let Some(value) = &edit.cell_value {
        value.bind_formula(&mut tag);
    }
    if edit.text.is_none() && expansion.is_none() {
        if !changes.is_empty() {
            let empty = target.is_empty_element();
            out.push(Splice {
                range: start_tag_range(target),
                bytes: tag,
                start_tag: !empty,
            });
        }
        return Ok(());
    }
    // A whole replacement: start tag, new content, end tag.
    let mut bytes = open_form(&tag);
    if let Some(text) = &edit.text {
        if (edit.cell_value.is_some() || edit.stale)
            && edit.cell_paragraph.is_none()
            && edit.kept.is_empty()
            && let Some(inner) = target.value_span()
        {
            bytes.push_str(&content[target.content_range().start..inner.start]);
            xml::encode_text(&mut bytes, prefixes, text);
            bytes.push_str(&content[inner.end..target.content_range().end]);
        } else if kind == Kind::Cell
            && let Some(style) = &edit.cell_paragraph
        {
            render_kept_paragraph(&mut bytes, prefixes, Some(style), content, text, &edit.kept);
        } else {
            let style = edit.cell_paragraph.as_deref();
            whole_content(
                target,
                text,
                &edit.kept,
                style,
                edit.comment.as_deref(),
                &mut bytes,
            )?;
        }
    } else if let Some(fragments) = expansion {
        for fragment in fragments {
            push_fragment(&mut bytes, content, fragment, moves, out.len());
        }
    }
    bytes.push_str(&end_tag(&tag));
    out.push(Splice {
        range: target.range(),
        bytes,
        start_tag: false,
    });
    Ok(())
}

/// The new content of an element whose text is replaced.
fn whole_content(
    target: Node<'_>,
    text: &str,
    kept: &[Kept],
    note_style: Option<&str>,
    comment: Option<&comment::CommentUpdate>,
    out: &mut String,
) -> Result<()> {
    let body = target.body();
    let prefixes = body.prefixes();
    let content = body.content();
    match target.kind() {
        Kind::Paragraph | Kind::Heading | Kind::Span | Kind::Hyperlink => {
            super::kept::encode(out, prefixes, content, text, kept);
        },
        Kind::Cell | Kind::ListItem | Kind::TextBox => {
            let style = target
                .children()
                .find(|child| matches!(child.kind(), Kind::Paragraph | Kind::Heading))
                .and_then(Node::style_name);
            if target.kind() == Kind::TextBox && text.contains('\n') {
                drawing::paragraphs(out, prefixes, style.as_deref(), content, text, kept);
            } else {
                render_kept_paragraph(out, prefixes, style.as_deref(), content, text, kept);
            }
        },
        Kind::Footnote | Kind::Endnote => {
            let range = target.content_range();
            for (name, child) in direct_children(&content[range.clone()])? {
                if prefixes.is(name.as_bytes(), Ns::Text, "note-citation") {
                    let child = range.start + child.start..range.start + child.end;
                    out.push_str(&content[child]);
                }
            }
            prefixes.tag(out, "<", Ns::Text, "note-body", ">");
            let style = target.children().next().and_then(Node::style_name);
            let style = note_style.or(style.as_deref());
            render_kept_paragraph(out, prefixes, style, content, text, kept);
            prefixes.tag(out, "</", Ns::Text, "note-body", ">");
        },
        Kind::Annotation => {
            comment::whole_header(target, comment, out)?;
            render_kept_paragraph(out, prefixes, None, content, text, kept);
        },
        other => {
            return Err(invalid(format!(
                "ODT {other:?} nodes have no settable text"
            )));
        },
    }
    Ok(())
}

/// One `meta.xml` publication for the staged metadata edits, through the
/// shared ODF metadata engine.
fn metadata_publication(
    document: &Document,
    fields: &litchi_odf_common::metadata::Assignments,
) -> Result<Publication> {
    fields
        .plan_publication(document.transaction_package())
        .map_err(metadata_error)
}

fn metadata_error(error: litchi_odf_common::Error) -> Error {
    match error {
        litchi_odf_common::Error::Core(error) => error,
        other => invalid(other.to_string()),
    }
}

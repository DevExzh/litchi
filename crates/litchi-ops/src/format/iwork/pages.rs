//! Apple Pages documents (`.pages`): the body's paragraphs and tables, the
//! sections with their headers and footers, and the body footnotes, read
//! from `litchi_pages::Package` and written through its focused
//! transactions.
//!
//! Each paragraph lies between native breaks in section text. The paragraph
//! writes (`set` of `text`, `add`, `remove`, `move`, `swap`) run the leaf's
//! paragraph transaction (`litchi_pages::section::paragraphs`), which turns
//! them into exact-source section-text splices: one splice for a whole run
//! of changes when it consumes no object anchor. A paragraph's `text`
//! excludes the anchor characters of the objects it holds (an inline table,
//! chart, image, or footnote mark, counted by `objects`); setting it keeps
//! those objects. Removing or moving a paragraph that holds an object is
//! refused: the object's own capability deletes or moves it.
//!
//! Tables are read from the leaf's body-table catalog and cell reader
//! (`/body/tbl[N]/tr[R]/tc[C]`), built the first time a read reaches a
//! table; their cells write through `table::values` and the
//! tables are removed through the deletion transaction. Sections are added
//! and removed through `section::lifecycle`. Section names, header and
//! footer text, footnote text and the document properties
//! (`set("/metadata", ..)`) write through their leaf families.

use std::collections::BTreeMap;

use litchi_core::{FileFormat, Position};
use litchi_pages::footnote::Kind as NoteKind;
use litchi_pages::header_footer::{HeaderFooterSelector, Kind as HeaderKind, Template};
use litchi_pages::section::paragraphs::is_break;
use litchi_pages::section::text_style::CharacterProperties;
use litchi_pages::{BodyChartSelector, BodyTableSelector, Package};

use super::tree::{ROOT, count, text};
use super::write::{
    Chain, Commit, LeafPatch, bound, element_refusal, finish, key_refusal, leaf_refusal, refusal,
    resolve,
};
use super::{
    Flavor, Iwork, LeafError, Node, Owner, TreeBuilder, clearable_writable, element, writable,
};
use crate::Result;
use crate::error::Code;
use crate::new_node::NewNode;
use crate::node::spec::{FormatSpec, GapSpec, PropSpec, Subject};
use crate::path::{Path, PathArg};
use crate::props::{PropValue, Props};
use crate::target::TargetArg;
use crate::transaction::{LimitKind, SemanticLimits};
use crate::value::ValueType;

kinds! {
    /// The element kinds of a Pages document.
    Kind: &crate::path::vocabulary::PAGES, root Document {
        Document => "document",
        Body => "body",
        Paragraph => "p",
        Section => "section",
        Table => "tbl",
        Row => "tr",
        Cell => "tc",
        Header => "header",
        Footer => "footer",
        Footnotes => "footnotes",
        Footnote => "footnote",
        Endnotes => "endnotes",
        Endnote => "endnote",
        Chart => "chart",
        Drawing => "drawing",
    }
}

const DOCUMENT_PROPS: &[PropSpec] = &[
    PropSpec::new("sectionCount", ValueType::Int),
    PropSpec::new("paragraphCount", ValueType::Int),
    PropSpec::new("tableCount", ValueType::Int),
];

const BODY_PROPS: &[PropSpec] = &[PropSpec::new("paragraphCount", ValueType::Int)];

const DRAWING_PROPS: &[PropSpec] = &[
    PropSpec::new("page", ValueType::Int),
    PropSpec::new("type", ValueType::Text),
    PropSpec::new("text", ValueType::Text),
    PropSpec::new("name", ValueType::Text),
    PropSpec::new("rows", ValueType::Int),
    PropSpec::new("columns", ValueType::Int),
];

/// A property `set` writes and `add` accepts.
const fn addable(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = writable(name, ty);
    spec.access.add = true;
    spec
}

/// A property `set` writes but the tree does not read back.
const fn set_only(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access = crate::node::spec::Access {
        get: false,
        set: true,
        add: false,
    };
    spec
}

/// A font size in points.
const FONT_SIZE: ValueType = ValueType::Length(crate::value::LengthSpec::FONT_SIZE);
/// A font color.
const FONT_COLOR: ValueType = ValueType::Color(crate::value::ColorContext::Drawing);

pub(crate) const PARAGRAPH_PROPS: &[PropSpec] = &[
    addable("text", ValueType::Text),
    PropSpec::new("section", ValueType::Int),
    PropSpec::new("objects", ValueType::Int),
    set_only("font.bold", ValueType::Bool),
    set_only("font.italic", ValueType::Bool),
    set_only("font.underline", ValueType::Bool),
    set_only("font.strike", ValueType::Bool),
    set_only("font.size", FONT_SIZE),
    set_only("font.name", ValueType::Text),
    set_only("font.color", FONT_COLOR),
];

pub(crate) const SECTION_PROPS: &[PropSpec] = &[
    writable("name", ValueType::Text),
    writable("text", ValueType::Text),
    PropSpec::new("paragraphCount", ValueType::Int),
];

/// A readable property `add` also accepts.
const fn readable_add(name: &'static str, ty: ValueType) -> PropSpec {
    let mut spec = PropSpec::new(name, ty);
    spec.access.add = true;
    spec
}

const TABLE_PROPS: &[PropSpec] = &[
    readable_add("name", ValueType::Text),
    readable_add("rows", ValueType::Int),
    readable_add("columns", ValueType::Int),
    {
        let mut spec = PropSpec::new("data", ValueType::Text);
        spec.access = crate::node::spec::Access {
            get: false,
            set: false,
            add: true,
        };
        spec
    },
];

const ROW_PROPS: &[PropSpec] = &[PropSpec::new("cellCount", ValueType::Int)];

const CELL_PROPS: &[PropSpec] = &[
    writable("text", ValueType::Text),
    clearable_writable("comment", ValueType::Text),
    PropSpec::new("formula", ValueType::Text),
    PropSpec::new("type", ValueType::Text),
    {
        let mut spec = PropSpec::new("value", ValueType::Scalar);
        spec.access = crate::node::spec::Access {
            get: false,
            set: true,
            add: false,
        };
        spec
    },
];

const CHART_PROPS: &[PropSpec] = &[clearable_writable("font.size", FONT_SIZE)];

const REGION_PROPS: &[PropSpec] = &[
    writable("text", ValueType::Text),
    PropSpec::new("template", ValueType::Text),
    PropSpec::new("slot", ValueType::Int),
];

const FOOTNOTES_PROPS: &[PropSpec] = &[PropSpec::new("count", ValueType::Int)];

const FOOTNOTE_PROPS: &[PropSpec] = &[
    addable("text", ValueType::Text),
    readable_add("mark", ValueType::Text),
];

const ENDNOTE_PROPS: &[PropSpec] = &[
    addable("text", ValueType::Text),
    readable_add("mark", ValueType::Text),
    readable_add("scope", ValueType::Text),
];

static GAPS: [GapSpec; 2] = [
    GapSpec {
        subject: Subject::ElementWire("r"),
        code: Code::UnsupportedCapability,
        follow_up: "follow-up: Pages run elements",
        reason: "Pages body text has no run elements in the tree yet; character properties are written on a whole paragraph (`font.*` on `p`) through the leaf's section::text_style family, and Package::section_text_runs reads the runs",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "get",
            element: "metadata",
            context: "path-read",
        },
        code: Code::UnsupportedCapability,
        follow_up: "Pages metadata node",
        reason: "`set(\"/metadata\", ..)` writes the document properties through the leaf metadata family; the path is set-only, and reads go through File::metadata()",
    },
];

static OPERATION_GAPS: [GapSpec; 4] = [
    GapSpec {
        subject: Subject::OperationWire {
            verb: "set",
            element: "tc",
            context: "cells in a formula graph",
        },
        code: Code::UnsupportedCapability,
        follow_up: "not supported yet",
        reason: "body-table cells take text, numbers, booleans and clears through table::values; a formula cell, or one a formula or chart reads, is refused so no calculation cache goes stale",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "add",
            element: "tbl",
            context: "a document without a body table",
        },
        code: Code::UnsupportedCapability,
        follow_up: "follow-up: a built-in table template",
        reason: "a new body table copies the structure (styles, header counts, storage layout) of the document's first body table; a document without one has none to copy",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "remove",
            element: "p",
            context: "a paragraph that anchors a chart, image or footnote",
        },
        code: Code::UnsupportedCapability,
        follow_up: "follow-up: delete those anchored objects with their paragraph",
        reason: "a paragraph whose anchors are all body tables is removed with its tables; removing one that anchors a chart, image or footnote, or moving any anchored paragraph, would delete or move an object the leaf has no transaction for here",
    },
    GapSpec {
        subject: Subject::OperationWire {
            verb: "create",
            element: "document",
            context: "a document with a fresh identity",
        },
        code: Code::UnsupportedCapability,
        follow_up: "litchi_pages::builder::Builder with Identity::generate",
        reason: "`create` returns the deterministic minimal Pages document (`Package::new`); a fresh document identity is an explicit leaf builder input",
    },
];

/// The Pages spec table.
pub(crate) static SPEC: FormatSpec<Kind> = FormatSpec {
    root: Kind::Document,
    elements: &[
        element(
            Kind::Document,
            "document",
            &["document"],
            &[],
            &[
                Kind::Body,
                Kind::Section,
                Kind::Footnotes,
                Kind::Endnotes,
                Kind::Drawing,
            ],
            &["/"],
            DOCUMENT_PROPS,
        ),
        element(
            Kind::Body,
            "body",
            &["body"],
            &[Kind::Document],
            &[Kind::Paragraph, Kind::Table, Kind::Chart],
            &["/body"],
            BODY_PROPS,
        ),
        element(
            Kind::Paragraph,
            "paragraph",
            &["p", "paragraph"],
            &[Kind::Body],
            &[],
            &["/body/p[N]"],
            PARAGRAPH_PROPS,
        ),
        element(
            Kind::Section,
            "section",
            &["section"],
            &[Kind::Document],
            &[Kind::Header, Kind::Footer],
            &["/section[N]"],
            SECTION_PROPS,
        ),
        element(
            Kind::Table,
            "table",
            &["table", "tbl"],
            &[Kind::Body],
            &[Kind::Row],
            &["/body/tbl[N]"],
            TABLE_PROPS,
        ),
        element(
            Kind::Row,
            "row",
            &["row", "tr"],
            &[Kind::Table],
            &[Kind::Cell],
            &["/body/tbl[N]/tr[N]"],
            ROW_PROPS,
        ),
        element(
            Kind::Cell,
            "cell",
            &["cell", "tc"],
            &[Kind::Row],
            &[],
            &["/body/tbl[N]/tr[N]/tc[N]"],
            CELL_PROPS,
        ),
        element(
            Kind::Header,
            "header",
            &["header"],
            &[Kind::Section],
            &[],
            &["/section[N]/header[N]"],
            REGION_PROPS,
        ),
        element(
            Kind::Footer,
            "footer",
            &["footer"],
            &[Kind::Section],
            &[],
            &["/section[N]/footer[N]"],
            REGION_PROPS,
        ),
        element(
            Kind::Footnotes,
            "footnotes",
            &["footnotes"],
            &[Kind::Document],
            &[Kind::Footnote],
            &["/footnotes"],
            FOOTNOTES_PROPS,
        ),
        element(
            Kind::Footnote,
            "footnote",
            &["footnote"],
            &[Kind::Footnotes],
            &[],
            &["/footnotes/footnote[N]"],
            FOOTNOTE_PROPS,
        ),
        element(
            Kind::Endnotes,
            "endnotes",
            &["endnotes"],
            &[Kind::Document],
            &[Kind::Endnote],
            &["/endnotes"],
            FOOTNOTES_PROPS,
        ),
        element(
            Kind::Endnote,
            "endnote",
            &["endnote"],
            &[Kind::Endnotes],
            &[],
            &["/endnotes/endnote[N]"],
            ENDNOTE_PROPS,
        ),
        element(
            Kind::Chart,
            "chart",
            &["chart"],
            &[Kind::Body],
            &[],
            &["/body/chart[N]"],
            CHART_PROPS,
        ),
        element(
            Kind::Drawing,
            "drawing",
            &["drawing"],
            &[Kind::Document],
            &[],
            &["/drawing[N]"],
            DRAWING_PROPS,
        ),
    ],
    gaps: &GAPS,
};

crate::node::spec::check_format_spec!(SPEC);

/// The Pages flavor.
pub(crate) struct Pages;

impl Flavor for Pages {
    type Kind = Kind;
    const FORMAT: FileFormat = FileFormat::Pages;
    const SPEC: &'static FormatSpec<Kind> = &SPEC;
    const TOP: &'static [Kind] = &[Kind::Body];
    const SINGLETONS: &'static [Kind] = &[Kind::Body, Kind::Footnotes, Kind::Endnotes];
}

/// The elements `set` writes, `add` creates and `remove` deletes.
pub(crate) static WRITES: super::Writes = super::Writes {
    settable: &[
        "p", "section", "tc", "header", "footer", "footnote", "endnote", "chart",
    ],
    addable: &["p", "footnote", "endnote", "section", "tbl"],
    removable: &["p", "tbl", "footnote", "endnote", "section"],
    movable: &["p"],
    gaps: &OPERATION_GAPS,
};

/// The native anchors a paragraph's text can hold: an inline object marker
/// and a footnote anchor.
pub(crate) const fn is_anchor(character: char) -> bool {
    matches!(character, '\u{fffc}' | '\u{000e}')
}

/// The leaf position of a paragraph: its section and line.
const SECTION: usize = 0;
const LINE: usize = 1;

/// The proof of one Pages leaf transaction.
#[derive(Debug)]
pub(crate) enum Patch {
    Text(litchi_pages::section::text::Patch),
    DrawingText(litchi_pages::drawable::text::Patch),
    Paragraphs(litchi_pages::section::paragraphs::Patch),
    Name(litchi_pages::section::name::Patch),
    HeaderFooter(litchi_pages::header_footer::text::Patch),
    Footnote(litchi_pages::footnote::text::Patch),
    Footnotes(litchi_pages::footnote::body::transaction::Patch),
    Settings(litchi_pages::document_settings::Patch),
    Metadata(litchi_pages::metadata::Patch),
    TextStyle(litchi_pages::section::text_style::Patch),
    ChartFontSize(litchi_pages::chart::font::Patch),
    TableValues(litchi_pages::table::values::Patch),
    TableComments(litchi_pages::table::comments::Patch),
    SectionLifecycle(litchi_pages::section::lifecycle::Patch),
    TableDeletion(
        #[allow(
            dead_code,
            reason = "retained as the leaf's reversible proof; a committed deletion is never a no-op"
        )]
        litchi_pages::table::deletion::Patch,
    ),
    /// A body-table creation.
    TableCreation(litchi_pages::table::creation::Patch),
}

impl Patch {
    pub(crate) fn is_noop(&self) -> bool {
        match self {
            Self::Text(patch) => patch.is_noop(),
            Self::DrawingText(patch) => patch.is_noop(),
            Self::Paragraphs(patch) => patch.is_noop(),
            Self::Name(patch) => patch.is_noop(),
            Self::HeaderFooter(patch) => patch.is_noop(),
            Self::Footnote(patch) => patch.is_noop(),
            Self::Footnotes(patch) => patch.is_noop(),
            Self::Settings(patch) => patch.is_noop(),
            Self::Metadata(patch) => patch.is_noop(),
            Self::TextStyle(patch) => patch.is_noop(),
            Self::ChartFontSize(patch) => patch.is_noop(),
            Self::TableValues(patch) => patch.is_noop(),
            Self::TableComments(patch) => patch.is_noop(),
            Self::SectionLifecycle(patch) => patch.is_noop(),
            Self::TableDeletion(_) => false,
            Self::TableCreation(patch) => patch.is_noop(),
        }
    }
}

/// Record one committed Pages transaction on the chain.
fn push(chain: &mut Chain<Package>, package: Package, patch: Patch) {
    let changed = !patch.is_noop();
    chain.push(package, LeafPatch::Pages(patch), changed);
}

/// The leaf failure of a Pages transaction.
fn failure(error: LeafError) -> crate::Error {
    leaf_refusal(error, FileFormat::Pages)
}

/// A Pages page-layout document retains its body storage even when
/// the application exposes no flowing text, sections or body tables.
pub(crate) fn body_is_enabled(package: &Package) -> Result<bool> {
    package
        .body_is_enabled()
        .map_err(|error| super::leaf_error(LeafError::PagesSettings(error), FileFormat::Pages))
}

fn require_body(package: &Package) -> Result<()> {
    if !body_is_enabled(package)? {
        return Err(refusal(
            Code::UnsupportedCapability,
            "this Pages page-layout document has no enabled text body",
        ));
    }
    Ok(())
}

pub(super) fn check_table_catalog(file: &Iwork) -> Result<()> {
    if let Some(package) = file.pages()
        && body_is_enabled(package)?
    {
        package.body_tables().map_err(|error| {
            super::leaf_error(LeafError::PagesTableCatalog(error), FileFormat::Pages)
        })?;
    }
    Ok(())
}

/// The text of section `index`: the section's own body text when the leaf
/// can address it, else its rendered plain text.
pub(crate) fn section_text(package: &Package, index: usize) -> String {
    match package.section_text(index) {
        Ok(text) => text.to_owned(),
        Err(_) => package
            .sections()
            .get(index)
            .map(litchi_pages::section::Section::plain_text)
            .unwrap_or_default(),
    }
}

/// A paragraph's visible text (without anchors) and its anchor count.
pub(crate) fn visible(paragraph: &str) -> (String, usize) {
    let objects = paragraph.chars().filter(|c| is_anchor(*c)).count();
    if objects == 0 {
        return (paragraph.to_owned(), 0);
    }
    (
        paragraph.chars().filter(|c| !is_anchor(*c)).collect(),
        objects,
    )
}

fn chart_font_size(value: &PropValue<'_>) -> Result<litchi_pages::chart::font::TextPointSize> {
    let points = super::write::chart_font_points(value)?;
    litchi_pages::chart::font::TextPointSize::from_points(points).map_err(|_| {
        refusal(
            Code::InvalidValue,
            "a chart font size must be positive and finite",
        )
        .with_property_wire("font.size".to_owned())
    })
}

fn template_name(template: Template) -> &'static str {
    match template {
        Template::First => "first",
        Template::Even => "even",
        Template::Odd => "odd",
    }
}

const fn template_ordinal(template: Template) -> usize {
    template as usize
}

fn template_of(ordinal: u32) -> Template {
    match ordinal {
        0 => Template::First,
        1 => Template::Even,
        _ => Template::Odd,
    }
}

/// A note selector must distinguish absent notes from an unreadable
/// placement. The other document elements remain independently readable.
pub(super) fn check_note_placement(file: &Iwork) -> Result<()> {
    if let Some(package) = file.pages()
        && body_is_enabled(package)?
    {
        package
            .body_note_kind()
            .map_err(|error| failure(LeafError::PagesSettings(error)))?;
    }
    Ok(())
}

pub(super) fn check_query(file: &Iwork, plan: &crate::query::Plan<'_>) -> Result<()> {
    if plan.format() != FileFormat::Pages {
        return Ok(());
    }
    const DRAWINGS: u128 = 1 << Kind::Drawing as u8;
    if plan
        .compounds
        .iter()
        .any(|entry| !entry.any && entry.kinds & DRAWINGS != 0)
    {
        check_drawings(file)?;
    }
    const REGIONS: u128 = (1 << Kind::Header as u8) | (1 << Kind::Footer as u8);
    if plan
        .compounds
        .iter()
        .any(|c| c.any || c.kinds & REGIONS != 0)
    {
        file.check_regions()?;
    }
    const NOTES: u128 = (1 << Kind::Footnotes as u8)
        | (1 << Kind::Footnote as u8)
        | (1 << Kind::Endnotes as u8)
        | (1 << Kind::Endnote as u8);
    if plan
        .compounds
        .iter()
        .any(|compound| !compound.any && compound.kinds & NOTES != 0)
    {
        check_note_placement(file)?;
    }
    Ok(())
}

/// Build the tree of `package` without the section headers and footers:
/// reading them decodes every page template, so they join the tree the
/// first time a read reaches a section's children ([`build_full`]).
pub(crate) fn build(package: &Package) -> Result<(super::Tree, Box<[super::Part]>)> {
    build_with(package, false)
}

/// Build only the structural body/chart projection used by the canonical
/// chart path fast route. The ordinary tree remains unchanged for every other
/// path, query and view.
pub(crate) fn build_charts(package: &Package) -> Result<super::Tree> {
    let mut tree = TreeBuilder::new(SPEC.elements, Pages::SINGLETONS);
    if !body_is_enabled(package)? {
        return Ok(tree.build());
    }
    let body = tree.push(ROOT, Kind::Body).done();
    let charts = package.body_chart_arrangements().map_err(|error| {
        leaf_refusal(LeafError::PagesChartArrangement(error), FileFormat::Pages)
    })?;
    for chart in 0..charts.len() {
        tree.push(body, Kind::Chart).leaf([chart, 0, 0, 0]).done();
    }
    Ok(tree.build())
}

/// Build the complete tree of `package`, headers and footers included.
/// Every item of [`build`]'s tree keeps its index: the regions are pushed
/// last.
pub(crate) fn build_full(package: &Package) -> Result<(super::Tree, Box<[super::Part]>)> {
    build_with(package, true)
}

fn build_with(package: &Package, regions: bool) -> Result<(super::Tree, Box<[super::Part]>)> {
    let mut tree = TreeBuilder::new(SPEC.elements, Pages::SINGLETONS);
    if !body_is_enabled(package)? {
        build_drawings(package, &mut tree)?;
        tree.root()
            .prop("sectionCount", count(0))
            .prop("paragraphCount", count(0))
            .prop("tableCount", count(0))
            .done();
        return Ok((tree.build(), Box::default()));
    }
    let body = tree.push(ROOT, Kind::Body).done();
    let mut paragraphs = 0_usize;
    let sections = package.sections();
    let mut section_items = Vec::with_capacity(sections.len());
    for (index, section) in sections.iter().enumerate() {
        let value = section_text(package, index);
        let mut lines = 0_usize;
        for (line, paragraph) in value.split(is_break).enumerate() {
            let (shown, objects) = visible(paragraph);
            tree.push(body, Kind::Paragraph)
                .prop("text", text(Some(&shown)))
                .prop("section", count(index + 1))
                .prop("objects", count(objects))
                .text(shown)
                .leaf([index, line, 0, 0])
                .done();
            lines += 1;
        }
        paragraphs += lines;
        section_items.push((index, section.name().map(str::to_owned), value, lines));
    }
    // A malformed body-table catalog must remain visible through the direct
    // table APIs, but it must not hide unrelated body charts. The chart
    // projection has its own rooted attachment walk and can still build the
    // chart nodes when table metadata is damaged.
    let parts = super::optional_read(build_tables(package, &mut tree, body))?.unwrap_or_default();
    let tables = parts.len();
    if let Some(charts) = super::optional_read(
        package
            .body_chart_arrangements()
            .map_err(|e| failure(LeafError::PagesChartArrangement(e))),
    )? {
        for chart in 0..charts.len() {
            tree.push(body, Kind::Chart).leaf([chart, 0, 0, 0]).done();
        }
    }
    let mut section_indices = Vec::with_capacity(section_items.len());
    for (index, name, value, lines) in section_items {
        let section = tree
            .push(ROOT, Kind::Section)
            .prop("name", text(name.as_deref()))
            .prop("text", text(Some(&value)))
            .prop("paragraphCount", count(lines))
            .label(name.as_deref())
            .text(value)
            .leaf([index, 0, 0, 0])
            .done();
        section_indices.push(section);
    }
    if let Some(notes) = super::optional_read(package.body_footnotes().map_err(Into::into))?
        && let Some(kind) = super::optional_read(
            package
                .body_note_kind()
                .map_err(|e| failure(LeafError::PagesSettings(e))),
        )?
    {
        let scope = match kind {
            NoteKind::DocumentEndnotes => Some("document"),
            NoteKind::SectionEndnotes => Some("section"),
            _ => None,
        };
        // An empty collection remains a valid insertion target.
        let footnotes = tree
            .push(ROOT, Kind::Footnotes)
            .prop(
                "count",
                count(if scope.is_none() { notes.len() } else { 0 }),
            )
            .done();
        let endnotes = tree
            .push(ROOT, Kind::Endnotes)
            .prop(
                "count",
                count(if scope.is_some() { notes.len() } else { 0 }),
            )
            .done();
        let (container, item) = if scope.is_some() {
            (endnotes, Kind::Endnote)
        } else {
            (footnotes, Kind::Footnote)
        };
        for (index, note) in notes.iter().enumerate() {
            let mut entry = tree
                .push(container, item)
                .prop("text", text(Some(&note.text)))
                .prop("mark", text(note.custom_mark.as_deref()));
            if scope.is_some() {
                entry = entry.prop("scope", text(scope));
            }
            entry.text(note.text.as_ref()).leaf([index, 0, 0, 0]).done();
        }
    }
    build_drawings(package, &mut tree)?;
    tree.root()
        .prop("sectionCount", count(sections.len()))
        .prop("paragraphCount", count(paragraphs))
        .prop("tableCount", count(tables))
        .done();
    tree.draft(body)
        .prop("paragraphCount", count(paragraphs))
        .done();
    if regions {
        for region in super::optional_read(package.header_footer_regions().map_err(Into::into))?
            .unwrap_or_default()
        {
            let index = region.section_position().get();
            let Some(&section) = section_indices.get(index) else {
                continue;
            };
            let kind = match region.kind() {
                HeaderKind::Header => Kind::Header,
                HeaderKind::Footer => Kind::Footer,
            };
            tree.push(section, kind)
                .prop("text", text(Some(region.text())))
                .prop("template", text(Some(template_name(region.template()))))
                .prop("slot", count(region.slot_index()))
                .text(region.text())
                .leaf([
                    index,
                    template_ordinal(region.template()),
                    usize::from(region.kind() == HeaderKind::Footer),
                    region.slot_index(),
                ])
                .done();
        }
    }
    Ok((tree.build(), parts.into_boxed_slice()))
}

/// A focused drawing read must report errors in the page lists even when
/// an unrelated body read can still succeed.
pub(super) fn check_drawings(file: &Iwork) -> Result<()> {
    if let Some(package) = file.pages() {
        package
            .page_drawables()
            .map_err(|e| failure(LeafError::Pages(e)))?;
    }
    Ok(())
}

/// Page objects are independent of the flowing body. Keep a single sequence
/// across pages so an empty page costs nothing and an object never gets a
/// writable paragraph or body table address.
fn build_drawings(package: &Package, tree: &mut TreeBuilder<Kind>) -> Result<()> {
    use litchi_pages::drawable::PageDrawable;

    let Some(drawings) = super::optional_read(
        package
            .page_drawables()
            .map_err(|e| failure(LeafError::Pages(e))),
    )?
    else {
        return Ok(());
    };
    let mut remaining = litchi_core::text_output::DEFAULT_MAX_TEXT_OUTPUT_BYTES as usize;
    let limit = || {
        crate::Error::new(
            Code::LimitExceeded,
            "Pages drawings exceed the text output limit",
        )
        .with_format(FileFormat::Pages)
    };
    for (page, drawing) in drawings {
        let page_number = page.get().checked_add(1).ok_or_else(|| {
            crate::Error::new(
                Code::LimitExceeded,
                "Pages page number exceeds the index limit",
            )
            .with_format(FileFormat::Pages)
        })?;
        let mut entry = tree
            .push(ROOT, Kind::Drawing)
            .prop("page", count(page_number));
        let (kind, value) = match drawing {
            PageDrawable::TextBox(value) => ("textbox", value.clone()),
            PageDrawable::Shape(value) => ("shape", value.clone()),
            PageDrawable::Table { cells, .. } => {
                let table = cells.table();
                entry = entry
                    .prop("name", text(Some(table.name())))
                    .label(Some(table.name()))
                    .prop("rows", count(table.row_count() as usize))
                    .prop("columns", count(table.column_count() as usize));
                ("table", table.display_text(remaining).ok_or_else(limit)?)
            },
            _ => {
                return Err(crate::Error::new(
                    Code::UnsupportedCapability,
                    "this Pages drawing has no text projection",
                )
                .with_format(FileFormat::Pages));
            },
        };
        remaining = remaining.checked_sub(value.len()).ok_or_else(limit)?;
        entry
            .prop("type", text(Some(kind)))
            .prop("text", text(Some(&value)))
            .text(value)
            .done();
    }
    Ok(())
}

/// The body tables: a stand-in per table holding its name; returns the
/// parts holding their contents, one per table, which [`build_table`]
/// builds the first time a read reaches a table's properties or
/// children.
fn build_tables(
    package: &Package,
    tree: &mut TreeBuilder<Kind>,
    body: u32,
) -> Result<Vec<super::Part>> {
    let catalog = package
        .body_tables()
        .map_err(|error| leaf_refusal(LeafError::PagesTableCatalog(error), FileFormat::Pages))?;
    let mut parts = Vec::with_capacity(catalog.len());
    for (index, snapshot) in catalog.iter().enumerate() {
        let part = u32::try_from(parts.len() + 1).unwrap_or(u32::MAX);
        let stand_in = tree
            .push(body, Kind::Table)
            .prop("name", text(Some(snapshot.name())))
            .label(Some(snapshot.name()))
            .leaf([index, 0, 0, 0])
            .part(part)
            .done();
        parts.push(super::Part::Contents(super::part::Contents::new(
            index, stand_in,
        )));
    }
    Ok(parts)
}

/// Build the contents of the body table whose stand-in is `stand_in` and
/// whose catalog position is `index`: its size, rows and cells. A table
/// the leaf's cell reader refuses keeps its name without rows.
pub(super) fn build_table(
    package: &Package,
    stand_in: &super::tree::Item,
    index: usize,
    issue: &super::part::ReadIssue,
) -> super::Tree {
    let mut tree = TreeBuilder::from_stand_in(SPEC.elements, Pages::SINGLETONS, stand_in);
    let Some(read) = issue.optional(
        package
            .body_table_cells(BodyTableSelector::index(index))
            .map_err(|e| failure(LeafError::PagesTableCells(e))),
    ) else {
        return tree.build();
    };
    let rows = usize::try_from(read.row_count()).unwrap_or(usize::MAX);
    let columns = usize::try_from(read.column_count()).unwrap_or(usize::MAX);
    let mut comments: BTreeMap<(usize, usize), String> = BTreeMap::new();
    for comment in read.iter_comments() {
        let position = comment.position();
        comments.insert(
            (position.row() as usize, position.column() as usize),
            comment.comment().text().to_owned(),
        );
    }
    tree.root()
        .prop("rows", count(rows))
        .prop("columns", count(columns))
        .done();
    for row in 0..rows {
        let item = tree
            .push(ROOT, Kind::Row)
            .prop("cellCount", count(columns))
            .leaf([index, row, 0, 0])
            .done();
        for column in 0..columns {
            use litchi_pages::table::{format::At, read::Value};
            let cell = read.table().stored_cell(At::new(row as u32, column as u32));
            let kind = cell.map_or("empty", |cell| value_type(cell.value()));
            let formula = match cell.map(|cell| cell.value()) {
                Some(Value::Formula(expression)) => Some(expression.as_str()),
                _ => None,
            };
            let value = cell
                .map(|cell| cell.display_text().to_string())
                .unwrap_or_default();
            let comment = comments.get(&(row, column)).map(String::as_str);
            tree.push(item, Kind::Cell)
                .prop("text", text(Some(&value)))
                .prop("type", text(Some(kind)))
                .prop("formula", text(formula))
                .prop("comment", text(comment))
                .text(value)
                .leaf([index, row, column, 0])
                .done();
        }
    }
    tree.build()
}

/// The unified type name of a cell value.
fn value_type(value: &litchi_pages::table::read::Value) -> &'static str {
    use litchi_pages::table::read::Value;
    match value {
        Value::Empty => "empty",
        Value::Text(_) => "text",
        Value::Number(_) => "number",
        Value::Boolean(_) => "boolean",
        Value::Date(_) => "date",
        Value::Duration(_) => "duration",
        Value::Formula(_) => "formula",
        Value::Error(_) => "error",
    }
}

// ---------------------------------------------------------------------------
// Writes
// ---------------------------------------------------------------------------

/// Search raw section text so inline markers remain hard match boundaries.
/// Paragraphs and sections project the same body, so visit it only once.
pub(super) fn find(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    search: &mut super::find::Search<'_>,
) -> Result<Commit> {
    use litchi_pages::{DrawableSelector, body::Attachment, table::values::Value};
    file.check_regions()?;
    let mut nodes = resolve::<Pages>(file, target, search.limits.max_expanded_targets())?;
    let paragraphs = super::find::Search::paragraphs(&mut nodes, 1);
    let mut chain = Chain::new(package.clone());
    let mut cells = BTreeMap::<_, Vec<_>>::new();
    while let Some(node) = nodes.pop() {
        let item = node.item();
        let [section, line, row, slot] = item.leaf();
        let section = section as usize;
        match node.kind() {
            "document" => {
                for child in node.child_nodes() {
                    if child.kind() == "section" {
                        nodes.extend(child.child_nodes());
                    } else {
                        nodes.push(child);
                    }
                }
            },
            "body" | "section" | "paragraph" => {
                let whole = node.kind() == "body";
                let lines =
                    (node.kind() == "paragraph").then_some((&paragraphs, section as u32, 0));
                if whole {
                    check_table_catalog(file)?;
                    for child in node.child_nodes() {
                        if child.kind() == "table" {
                            nodes.push(child);
                        }
                    }
                    let (mut boxes, mut shapes) = (0, 0);
                    for (_, attachment) in package.body_attachments()? {
                        let (selector, text) = match attachment {
                            Attachment::TextBox(value) => {
                                boxes += 1;
                                (DrawableSelector::text_box(boxes - 1), value)
                            },
                            Attachment::Shape(value) => {
                                shapes += 1;
                                (DrawableSelector::shape(shapes - 1), value)
                            },
                            _ => continue,
                        };
                        let error = |e| failure(LeafError::PagesShapeText(e));
                        for (span, change) in search.storage(text, None)? {
                            let mut edit = chain
                                .package
                                .edit_body_drawable_text(selector)
                                .map_err(error)?;
                            edit.replace(span, &change.text).map_err(error)?;
                            let (package, patch) = edit
                                .commit_replacements(&change.spans)
                                .map_err(error)?
                                .into_parts();
                            push(&mut chain, package, Patch::DrawingText(patch));
                        }
                    }
                } else if lines.is_none() {
                    nodes.extend(node.child_nodes());
                }
                let sections = if whole {
                    0..package.sections().len()
                } else {
                    section..section + 1
                };
                for index in sections {
                    let error = |e| failure(LeafError::PagesText(e));
                    let text = package.section_text(index).map_err(error)?;
                    for (span, change) in search.storage(text, lines)? {
                        let mut edit = chain.package.edit_section_text(index).map_err(error)?;
                        edit.replace(span, &change.text).map_err(error)?;
                        let (package, patch) = edit
                            .commit_replacements(&change.spans)
                            .map_err(error)?
                            .into_parts();
                        push(&mut chain, package, Patch::Text(patch));
                    }
                }
            },
            "header" | "footer" => {
                let before = item.text().unwrap_or_default();
                let Some(change) = search.rewrite(before)? else {
                    continue;
                };
                let kind = if row == 0 {
                    HeaderKind::Header
                } else {
                    HeaderKind::Footer
                };
                let selector =
                    HeaderFooterSelector::index(section, template_of(line), kind, slot as usize);
                let error = |e| failure(LeafError::PagesHeaderFooter(e));
                let mut edit = chain
                    .package
                    .edit_header_footer_text(selector)
                    .map_err(error)?;
                if edit.before().map_err(error)? == change.text {
                    // Two templates can name the same storage.
                    continue;
                }
                edit.set(&change.text).map_err(error)?;
                let (package, patch) = edit
                    .commit_replacements(&change.spans)
                    .map_err(error)?
                    .into_parts();
                push(&mut chain, package, Patch::HeaderFooter(patch));
            },
            "table" | "row" | "footnotes" | "endnotes" => nodes.extend(node.child_nodes()),
            "cell" => {
                if let Some(text) = search.cell(&node)? {
                    cells
                        .entry(section)
                        .or_default()
                        .push((line, row, Value::Text(text)));
                }
            },
            "drawing" | "footnote" | "endnote" => {
                search.fixed(item.text().unwrap_or_default())?;
                if let Some(mark) = item.value("mark").and_then(crate::node::Value::as_str) {
                    search.fixed(mark)?;
                }
            },
            _ => {},
        }
        file.check_expansion(node.at())?;
    }
    for (table, values) in cells {
        commit_cells(&mut chain, table, values)?;
    }
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        search.limits,
    )
}

/// Paragraph text sets waiting for one paragraph transaction per section:
/// section → `(line, text)` in staging order (a list append is cheaper than
/// a map insert per set). [`Pending::flush`] stages every set
/// in that order, repeated lines included: the leaf publishes a run of sets
/// as one splice only where that equals publishing them one at a time.
#[derive(Debug, Default)]
struct Pending(BTreeMap<usize, Vec<(usize, String)>>);

impl Pending {
    fn stage(&mut self, section: usize, line: usize, value: String) {
        self.0.entry(section).or_default().push((line, value));
    }

    /// Commit the staged sets: one leaf paragraph transaction per section.
    fn flush(&mut self, chain: &mut Chain<Package>) -> Result<()> {
        let error = |error| failure(LeafError::PagesParagraphs(error));
        for (section, lines) in std::mem::take(&mut self.0) {
            let mut edit = chain
                .package
                .edit_section_paragraphs(section)
                .map_err(error)?;
            for (line, value) in &lines {
                edit.set(Position::new(*line), value).map_err(error)?;
            }
            let commit = edit.commit().map_err(error)?;
            let (package, patch) = commit.into_parts();
            push(chain, package, Patch::Paragraphs(patch));
        }
        Ok(())
    }
}

/// Read a single paragraph and reject separators that would split it.
fn paragraph_text(value: &PropValue<'_>) -> Result<String> {
    let value = super::write::text(value, "text")?.unwrap_or_default();
    if value.contains(is_break) {
        return Err(refusal(
            Code::InvalidValue,
            "a paragraph's text cannot contain a Pages paragraph break",
        )
        .with_property_wire("text".to_owned())
        .with_suggestion("add each paragraph separately, or set the section's `text`"));
    }
    Ok(value)
}

/// The leaf value of a body-table cell's `text` or `value`.
fn table_value(key: &str, value: &PropValue<'_>) -> Result<litchi_pages::table::values::Value> {
    use super::write::CellScalar;
    use litchi_pages::table::values::Value;
    Ok(match super::write::cell_scalar(key, value)? {
        CellScalar::Text(text) => Value::Text(text),
        CellScalar::Number(number) => Value::Number(number),
        CellScalar::Boolean(flag) => Value::Boolean(flag),
        CellScalar::Empty => Value::Empty,
    })
}

/// Commit the values of one body table's cells: one leaf table-values
/// transaction.
fn commit_cells(
    chain: &mut Chain<Package>,
    table: usize,
    values: Vec<(u32, u32, litchi_pages::table::values::Value)>,
) -> Result<()> {
    let error = |error| failure(LeafError::PagesTableValues(error));
    let mut edit = chain
        .package
        .edit_body_table_values(BodyTableSelector::index(table))
        .map_err(error)?;
    for (row, column, value) in values {
        edit.set(row, column, value).map_err(error)?;
    }
    let commit = edit.commit().map_err(error)?;
    let (package, patch) = commit.into_parts();
    push(chain, package, Patch::TableValues(patch));
    Ok(())
}

fn commit_comments(
    chain: &mut Chain<Package>,
    table: usize,
    comments: Vec<(u32, u32, Option<String>)>,
) -> Result<()> {
    let error = |error| failure(LeafError::PagesTableComments(error));
    for (row, column, comment) in comments {
        let cell = litchi_pages::table::format::At::new(row, column);
        let edit = chain
            .package
            .edit_body_table_cell_comment(BodyTableSelector::index(table), cell)
            .map_err(error)?;
        let commit = match comment {
            Some(comment) => edit.set(&comment).map_err(error)?.commit(),
            None => edit.clear().map_err(error)?.commit(),
        }
        .map_err(error)?;
        let patch = commit.patch().clone();
        push(chain, commit.into_package(), Patch::TableComments(patch));
    }
    Ok(())
}

/// A one-value set of a body-table cell named by the direct path
/// `/body/tbl[N]/tr[R]/tc[C]` (`table` for `tbl`; each of the last three
/// steps with one positional index, `body` with none), committed without
/// reading the table: the body lists the table's stand-in, and the leaf
/// transaction checks the cell against the table. `None` sends any other
/// target, and any failure, to the general route, which reports it.
fn direct_cell(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Option<Commit> {
    let mut entries = props.iter();
    let (Some((key, value)), None) = (entries.next(), entries.next()) else {
        return None;
    };
    let key = key.as_str();
    if key != "text" && key != "value" {
        return None;
    }
    let path = target.path()?.path();
    let [body, table, row, column] = path.steps() else {
        return None;
    };
    if !path.is_absolute()
        || body.name() != "body"
        || !body.predicates().is_empty()
        || !matches!(table.name(), "tbl" | "table")
        || row.name() != "tr"
        || column.name() != "tc"
    {
        return None;
    }
    let [table, row, column] = [table, row, column].map(|step| step.index().map(Position::get));
    let (table, row, column) = (table?, row?, column?);
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets()).ok()?;
    bound(LimitKind::Operations, 1, limits.max_operations()).ok()?;
    file.checked_tree().ok()?;
    let ordinal = crate::path::navigate::ElementKind::ordinal(Kind::Body);
    let body_at = file
        .kids(super::At::ROOT)
        .iter()
        .find(|&child| file.kind_at(child) == ordinal)?;
    let ordinal = crate::path::navigate::ElementKind::ordinal(Kind::Table);
    let table_at = file
        .kids(body_at)
        .iter()
        .filter(|&child| file.kind_at(child) == ordinal)
        .nth(table)?;
    let index = file.stand_in(table_at).leaf()[0] as usize;
    let mut chain = Chain::new(package.clone());
    let value = table_value(key, value).ok()?;
    let values = vec![(u32::try_from(row).ok()?, u32::try_from(column).ok()?, value)];
    commit_cells(&mut chain, index, values).ok()?;
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )
    .ok()
}

/// The comment-only direct-path setter. Unlike the legacy value fast path,
/// focused comment errors must remain terminal and must not retry the generic
/// tree route with a fresh budget.
fn direct_comment(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Option<Commit>> {
    let mut entries = props.iter();
    let (Some((key, value)), None) = (entries.next(), entries.next()) else {
        return Ok(None);
    };
    if key.as_str() != "comment" {
        return Ok(None);
    }
    let path = target.path().map(|target| target.path());
    let Some(path) = path else {
        return Ok(None);
    };
    let [body, table, row, column] = path.steps() else {
        return Ok(None);
    };
    if !path.is_absolute()
        || body.name() != "body"
        || !body.predicates().is_empty()
        || !matches!(table.name(), "tbl" | "table")
        || row.name() != "tr"
        || column.name() != "tc"
    {
        return Ok(None);
    }
    let [table, row, column] = [table, row, column].map(|step| step.index().map(Position::get));
    let (Some(table), Some(row), Some(column)) = (table, row, column) else {
        return Ok(None);
    };
    bound(LimitKind::ExpandedTargets, 1, limits.max_expanded_targets())?;
    bound(LimitKind::Operations, 1, limits.max_operations())?;
    file.checked_tree()?;
    let ordinal = crate::path::navigate::ElementKind::ordinal(Kind::Body);
    let Some(body_at) = file
        .kids(super::At::ROOT)
        .iter()
        .find(|&child| file.kind_at(child) == ordinal)
    else {
        return Ok(None);
    };
    let ordinal = crate::path::navigate::ElementKind::ordinal(Kind::Table);
    let Some(table_at) = file
        .kids(body_at)
        .iter()
        .filter(|&child| file.kind_at(child) == ordinal)
        .nth(table)
    else {
        return Ok(None);
    };
    let index = file.stand_in(table_at).leaf()[0] as usize;
    let comment = super::write::text(value, "comment")?;
    let mut chain = Chain::new(package.clone());
    commit_comments(
        &mut chain,
        index,
        vec![(
            u32::try_from(row).map_err(|_| refusal(Code::OutOfRange, "row is too large"))?,
            u32::try_from(column).map_err(|_| refusal(Code::OutOfRange, "column is too large"))?,
            comment,
        )],
    )?;
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )
    .map(Some)
}

/// Set properties on every target.
pub(crate) fn set(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    if is_metadata(target) {
        return set_metadata(file, package, props, limits);
    }
    require_body(package)?;
    if let Some(commit) = direct_comment(file, package, target, props, limits)? {
        return Ok(commit);
    }
    if let Some(commit) = direct_cell(file, package, target, props, limits) {
        return Ok(commit);
    }
    let nodes = resolve::<Pages>(file, target, limits.max_expanded_targets())?;
    let mut chain = Chain::new(package.clone());
    let mut pending = Pending::default();
    let mut operations = 0_usize;
    let mut cells: BTreeMap<usize, Vec<(u32, u32, litchi_pages::table::values::Value)>> =
        BTreeMap::new();
    let mut comments: BTreeMap<usize, Vec<(u32, u32, Option<String>)>> = BTreeMap::new();
    for node in &nodes {
        for (key, value) in props.iter() {
            operations += 1;
            bound(LimitKind::Operations, operations, limits.max_operations())?;
            let key = key.as_str();
            let leaf = node.item().leaf().map(|value| value as usize);
            match (node.item().type_name(), key) {
                ("paragraph", "text") => {
                    pending.stage(leaf[SECTION], leaf[LINE], paragraph_text(value)?);
                },
                ("paragraph", _) if key.len() > 5 && key[..5].eq_ignore_ascii_case("font.") => {
                    pending.flush(&mut chain)?;
                    let mut properties = CharacterProperties::new();
                    super::write::font_property(&mut properties, key, value, FONT_COLOR)?;
                    style_paragraph(&mut chain, leaf[SECTION], leaf[LINE], properties)?;
                },
                ("chart", "font.size") => {
                    pending.flush(&mut chain)?;
                    let error = |error| failure(LeafError::PagesChartFont(error));
                    let edit = chain
                        .package
                        .edit_body_chart_font_size(BodyChartSelector::index(leaf[0]))
                        .map_err(error)?;
                    let edit = if value.is_null() {
                        edit.reset_size().map_err(error)?
                    } else {
                        edit.set_size(chart_font_size(value)?).map_err(error)?
                    };
                    let commit = edit.commit().map_err(error)?;
                    let patch = commit.patch().clone();
                    push(
                        &mut chain,
                        commit.into_package(),
                        Patch::ChartFontSize(patch),
                    );
                },
                ("section", "text") => {
                    pending.flush(&mut chain)?;
                    let value = super::write::text(value, "text")?.unwrap_or_default();
                    let error = |error| failure(LeafError::PagesText(error));
                    let commit = chain
                        .package
                        .set_section_text(leaf[SECTION], &value)
                        .map_err(error)?;
                    let patch = commit.patch().clone();
                    push(&mut chain, commit.into_package(), Patch::Text(patch));
                },
                ("section", "name") => {
                    pending.flush(&mut chain)?;
                    let value = super::write::text(value, "name")?;
                    let error = |error| failure(LeafError::PagesName(error));
                    let mut edit = chain
                        .package
                        .edit_section_name(leaf[SECTION])
                        .map_err(error)?;
                    edit.set_name(value.as_deref()).map_err(error)?;
                    let commit = edit.commit().map_err(error)?;
                    let patch = commit.patch().clone();
                    push(&mut chain, commit.into_package(), Patch::Name(patch));
                },
                ("header" | "footer", "text") => {
                    pending.flush(&mut chain)?;
                    let value = super::write::text(value, "text")?.unwrap_or_default();
                    let kind = if leaf[2] == 0 {
                        HeaderKind::Header
                    } else {
                        HeaderKind::Footer
                    };
                    let selector = HeaderFooterSelector::index(
                        leaf[SECTION],
                        template_of(node.item().leaf()[1]),
                        kind,
                        leaf[3],
                    );
                    let error = |error| failure(LeafError::PagesHeaderFooter(error));
                    let mut edit = chain
                        .package
                        .edit_header_footer_text(selector)
                        .map_err(error)?;
                    edit.set(&value).map_err(error)?;
                    let commit = edit.commit().map_err(error)?;
                    let patch = commit.patch().clone();
                    push(
                        &mut chain,
                        commit.into_package(),
                        Patch::HeaderFooter(patch),
                    );
                },
                ("footnote" | "endnote", "text") => {
                    pending.flush(&mut chain)?;
                    let value = super::write::text(value, "text")?.unwrap_or_default();
                    let error = |error| failure(LeafError::PagesFootnote(error));
                    let mut edit = chain
                        .package
                        .edit_body_footnote_text(litchi_pages::footnote::body::Selector::index(
                            leaf[0],
                        ))
                        .map_err(error)?;
                    edit.set(&value).map_err(error)?;
                    let commit = edit.commit().map_err(error)?;
                    let patch = commit.patch().clone();
                    push(&mut chain, commit.into_package(), Patch::Footnote(patch));
                },
                ("cell", "text" | "value") => {
                    let value = table_value(key, value)?;
                    cells.entry(leaf[0]).or_default().push((
                        u32::try_from(leaf[1]).unwrap_or(u32::MAX),
                        u32::try_from(leaf[2]).unwrap_or(u32::MAX),
                        value,
                    ));
                },
                ("cell", "comment") => {
                    let value = super::write::text(value, "comment")?;
                    comments.entry(leaf[0]).or_default().push((
                        u32::try_from(leaf[1]).unwrap_or(u32::MAX),
                        u32::try_from(leaf[2]).unwrap_or(u32::MAX),
                        value,
                    ));
                },
                ("cell", _) => return Err(key_refusal(node, key)),
                ("paragraph" | "section" | "header" | "footer" | "footnote" | "endnote", _) => {
                    return Err(key_refusal(node, key));
                },
                ("chart", _) => return Err(key_refusal(node, key)),
                _ => return Err(element_refusal("set", node)),
            }
        }
    }
    pending.flush(&mut chain)?;
    for (table, values) in cells {
        commit_cells(&mut chain, table, values)?;
    }
    for (table, comments) in comments {
        commit_comments(&mut chain, table, comments)?;
    }
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        operations,
        limits,
    )
}

/// Style one whole paragraph of a section.
fn style_paragraph(
    chain: &mut Chain<Package>,
    section: usize,
    line: usize,
    properties: CharacterProperties,
) -> Result<()> {
    let text = chain
        .package
        .sections()
        .get(section)
        .and_then(|section| section.body_text())
        .ok_or_else(|| {
            refusal(
                Code::PathNotFound,
                "the section is no longer in the document",
            )
        })?;
    let lines: Vec<&str> = text.split(is_break).collect();
    let paragraph = lines.get(line).ok_or_else(|| {
        refusal(
            Code::PathNotFound,
            "the paragraph is no longer in its section",
        )
    })?;
    let start: usize = lines
        .iter()
        .take(line)
        .map(|line| line.encode_utf16().count() + 1)
        .sum();
    let length = paragraph.encode_utf16().count();
    if length == 0 {
        return Err(refusal(
            Code::InvalidArgument,
            "an empty paragraph has no characters to style",
        ));
    }
    let error = |error| failure(LeafError::PagesTextStyle(error));
    let span = litchi_pages::TextSpan::from_utf16_indexes(start, start + length)
        .map_err(|_| refusal(Code::InvalidArgument, "the paragraph span is out of range"))?;
    let mut edit = chain
        .package
        .edit_section_text_style(section)
        .map_err(error)?;
    edit.set(span, properties).map_err(error)?;
    let commit = edit.commit().map_err(error)?;
    let (package, patch) = commit.into_parts();
    push(chain, package, Patch::TextStyle(patch));
    Ok(())
}

/// Whether `target` is exactly the `/metadata` path.
fn is_metadata(target: &TargetArg<'_>) -> bool {
    target.path().is_some_and(|path| {
        let path = path.path();
        path.is_absolute()
            && matches!(path.steps(), [step]
                if step.predicates().is_empty() && step.name().eq_ignore_ascii_case("metadata"))
    })
}

/// The `/metadata` keys Pages stores and the root-metadata keys of other
/// formats it has no place for.
const METADATA_UNOWNED: [&str; 18] = [
    "application",
    "category",
    "company",
    "contentStatus",
    "contentType",
    "created",
    "extended.company",
    "extended.manager",
    "extended.template",
    "language",
    "lastModifiedBy",
    "lastPrinted",
    "manager",
    "modified",
    "revisionNumber",
    "subject",
    "template",
    "version",
];

/// `set("/metadata", props)`: title, author (`creator`), keywords and
/// description in one leaf transaction; `null` removes a property.
fn set_metadata(
    file: &Iwork,
    package: &Package,
    props: &Props<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    bound(LimitKind::Operations, props.len(), limits.max_operations())?;
    let error = |error| failure(LeafError::PagesMetadata(error));
    let mut edit = package.edit_metadata();
    for (key, value) in props.iter() {
        let name = key.as_str();
        if name.eq_ignore_ascii_case("keywords") {
            let keywords = crate::props::keyword_list(value).ok_or_else(|| {
                refusal(
                    Code::InvalidValue,
                    "the keywords take a list, or text separated by ';' or ','",
                )
                .with_property_wire(name.to_owned())
            })?;
            edit.set_keywords(&keywords).map_err(error)?;
            continue;
        }
        let value = match value {
            PropValue::Null => None,
            other => Some(other.as_text().ok_or_else(|| {
                refusal(Code::InvalidValue, "a metadata value must be text or null")
                    .with_property_wire(name.to_owned())
            })?),
        };
        match name.to_ascii_lowercase().as_str() {
            "title" => edit.set_title(value),
            "author" | "creator" => edit.set_author(value),
            "description" => edit.set_description(value),
            _ if METADATA_UNOWNED
                .iter()
                .any(|known| known.eq_ignore_ascii_case(name))
                || name.to_ascii_lowercase().starts_with("custom.") =>
            {
                return Err(refusal(
                    Code::UnsupportedCapability,
                    "Pages stores title, author, keywords and description",
                )
                .with_property_wire(name.to_owned())
                .with_suggestion("set title, author, keywords or description"));
            },
            _ => {
                return Err(refusal(
                    Code::UnsupportedProperty,
                    "the metadata key is not a Pages document property",
                )
                .with_property_wire(name.to_owned())
                .with_suggestion("use title, author, keywords or description"));
            },
        }
        .map_err(error)?;
    }
    let commit = edit.commit().map_err(error)?;
    let (next, patch) = commit.into_parts();
    let mut chain = Chain::new(package.clone());
    push(&mut chain, next, Patch::Metadata(patch));
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        props.len(),
        limits,
    )
}

/// Every paragraph's `(section, line)`, in body order.
fn paragraph_positions(file: &Iwork) -> Vec<(usize, usize)> {
    let tree = file.tree();
    tree.items()
        .iter()
        .filter(|item| item.type_name() == "paragraph")
        .map(|item| {
            let leaf = item.leaf();
            (leaf[0] as usize, leaf[1] as usize)
        })
        .collect()
}

/// The paragraph node at `path`.
fn paragraph_at<'f>(file: &'f Iwork, path: &PathArg<'_>) -> Result<Node<'f>> {
    let node = super::write::node_at::<Pages>(file, path)?;
    if node.item().type_name() == "paragraph" {
        Ok(node)
    } else {
        Err(refusal(
            Code::InvalidArgument,
            "a Pages paragraph is placed relative to another paragraph",
        ))
    }
}

/// The `(section, line)` a paragraph inserted at global position `index`
/// lands at: before the paragraph now at `index`, or at the end of the last
/// section.
fn insertion_point(positions: &[(usize, usize)], index: usize) -> Result<(usize, usize)> {
    if let Some(&(section, line)) = positions.get(index) {
        return Ok((section, line));
    }
    if index == positions.len() {
        let (section, line) = positions.last().copied().unwrap_or((0, 0));
        return Ok((section, line + 1));
    }
    Err(refusal(
        Code::OutOfRange,
        "the insertion position is outside the body's paragraphs",
    ))
}

/// Add one paragraph to the body.
pub(crate) fn add(
    file: &Iwork,
    package: &Package,
    parent: &PathArg<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    require_body(package)?;
    file.checked_tree()?;
    let parent_node = super::write::node_at::<Pages>(file, parent)?;
    let kind = node.kind_name().to_ascii_lowercase();
    if matches!(kind.as_str(), "footnote" | "endnote") {
        return add_note(file, package, &parent_node, node, limits);
    }
    if kind == "section" {
        return add_section(file, package, &parent_node, node, limits);
    }
    if matches!(kind.as_str(), "tbl" | "table") {
        return add_table(file, package, &parent_node, node, limits);
    }
    if !matches!(kind.as_str(), "p" | "paragraph") {
        return Err(refusal(
            Code::UnsupportedCapability,
            "a Pages body accepts paragraphs, tables and sections",
        ));
    }
    let mut value = String::new();
    for (key, prop) in node.props().iter() {
        if key.as_str() == "text" {
            value = paragraph_text(prop)?;
        } else {
            return Err(super::write::unwritable("paragraph", key.as_str()));
        }
    }
    let positions = paragraph_positions(file);
    let (section, line) = match parent_node.item().type_name() {
        "body" => {
            use crate::Placement;
            let index = match node.placement() {
                None | Some(Placement::End) => positions.len(),
                Some(Placement::Start) => 0,
                Some(Placement::Position(position)) | Some(Placement::Into(_, Some(position))) => {
                    position.get()
                },
                Some(Placement::Into(_, None)) => positions.len(),
                Some(Placement::Before(path)) => {
                    let anchor = paragraph_at(file, path)?;
                    let leaf = anchor.item().leaf();
                    return add_at(
                        file,
                        package,
                        leaf[0] as usize,
                        leaf[1] as usize,
                        &value,
                        limits,
                    );
                },
                Some(Placement::After(path)) => {
                    let anchor = paragraph_at(file, path)?;
                    let leaf = anchor.item().leaf();
                    return add_at(
                        file,
                        package,
                        leaf[0] as usize,
                        leaf[1] as usize + 1,
                        &value,
                        limits,
                    );
                },
            };
            insertion_point(&positions, index)?
        },
        "section" => {
            let section = parent_node.item().leaf()[0] as usize;
            let lines = positions.iter().filter(|(s, _)| *s == section).count();
            (section, lines)
        },
        _ => return Err(element_refusal("add", &parent_node)),
    };
    add_at(file, package, section, line, &value, limits)
}

/// Add a section: a section break and a new section copying the page
/// masters, headers and footers of the section it follows. The placement
/// names where it goes among the sections (the end by default); the first
/// section always begins the body, so a new one cannot precede it. `name`
/// is the only property: the new section starts empty.
fn add_section(
    file: &Iwork,
    package: &Package,
    parent: &Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    use crate::Placement;
    if parent.item().type_name() != "document" {
        return Err(element_refusal("add", parent));
    }
    let mut name = None;
    for (key, prop) in node.props().iter() {
        if key.as_str() == "name" {
            name = super::write::text(prop, "name")?;
        } else {
            return Err(super::write::unwritable("section", key.as_str()));
        }
    }
    let count = package.sections().len();
    let section_at = |path: &PathArg<'_>| -> Result<usize> {
        let anchor = super::write::node_at::<Pages>(file, path)?;
        if anchor.item().type_name() != "section" {
            return Err(refusal(
                Code::InvalidArgument,
                "a section is placed before or after another section",
            ));
        }
        Ok(anchor.item().leaf()[SECTION] as usize)
    };
    // The new section's final position among the sections.
    let index = match node.placement() {
        None | Some(Placement::End | Placement::Into(_, None)) => count,
        Some(Placement::Start) => 0,
        Some(Placement::Position(position) | Placement::Into(_, Some(position))) => position.get(),
        Some(Placement::Before(path)) => section_at(path)?,
        Some(Placement::After(path)) => section_at(path)? + 1,
    };
    if index == 0 {
        return Err(refusal(
            Code::InvalidArgument,
            "the first section begins the body; a new section follows another one",
        ));
    }
    if index > count {
        return Err(refusal(
            Code::OutOfRange,
            "the insertion position is outside the document's sections",
        ));
    }
    let error = |error| failure(LeafError::PagesSectionLifecycle(error));
    let commit = package
        .edit_section_lifecycle()
        .add(index - 1, name.as_deref())
        .map_err(error)?
        .commit()
        .map_err(error)?;
    let (next, patch) = commit.into_parts();
    let mut chain = Chain::new(package.clone());
    push(&mut chain, next, Patch::SectionLifecycle(patch));
    let commit = finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )?;
    let path = Path::parse(&format!("/section[{}]", index + 1))
        .map_err(|_error| refusal(Code::InternalError, "the new section's path"))?
        .into_owned();
    Ok((commit, path))
}

/// Insert a paragraph at `(section, line)` and name its new path.
fn add_at(
    file: &Iwork,
    package: &Package,
    section: usize,
    line: usize,
    value: &str,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    let error = |error| failure(LeafError::PagesParagraphs(error));
    let mut edit = package.edit_section_paragraphs(section).map_err(error)?;
    edit.insert(Position::new(line), value).map_err(error)?;
    let commit = edit.commit().map_err(error)?;
    let (next, patch) = commit.into_parts();
    let mut chain = Chain::new(package.clone());
    push(&mut chain, next, Patch::Paragraphs(patch));
    let commit = finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )?;
    let index = paragraph_positions(&commit.after)
        .iter()
        .position(|position| *position == (section, line))
        .ok_or_else(|| refusal(Code::InternalError, "the added paragraph is missing"))?;
    let path = Path::parse(&format!("/body/p[{}]", index + 1))?.into_owned();
    Ok((commit, path))
}

/// Add a body table: a new empty paragraph at the placement (among the
/// body's paragraphs; the end by default), then a table cloned from the
/// document's first body table anchored in it, with `rows`, `cols` (or
/// `columns`), `name` and `data` (rows separated by `;`, cells by `,`).
fn add_table(
    file: &Iwork,
    package: &Package,
    parent: &Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    use crate::Placement;
    if parent.item().type_name() != "body" {
        return Err(
            refusal(Code::InvalidArgument, "a Pages table is added to the body")
                .with_suggestion("add(\"/body\", tbl)"),
        );
    }
    let mut request = super::write::TableRequest::default();
    for (key, prop) in node.props().iter() {
        if !request.key(key.as_str(), prop)? {
            return Err(super::write::unwritable("table", key.as_str()));
        }
    }
    let (rows, columns, cells) = request.shape()?;
    if request.name.as_deref() == Some("") {
        return Err(
            refusal(Code::InvalidValue, "a Pages table name cannot be empty")
                .with_property_wire("name"),
        );
    }
    let positions = paragraph_positions(file);
    let global = |path: &PathArg<'_>| -> Result<usize> {
        let anchor = paragraph_at(file, path)?;
        let leaf = anchor.item().leaf();
        let at = (leaf[SECTION] as usize, leaf[LINE] as usize);
        positions
            .iter()
            .position(|position| *position == at)
            .ok_or_else(|| refusal(Code::PathNotFound, "the anchor paragraph is missing"))
    };
    let index = match node.placement() {
        None | Some(Placement::End | Placement::Into(_, None)) => positions.len(),
        Some(Placement::Start) => 0,
        Some(Placement::Position(position) | Placement::Into(_, Some(position))) => position.get(),
        Some(Placement::Before(path)) => global(path)?,
        Some(Placement::After(path)) => global(path)? + 1,
    };
    let (section, line) = insertion_point(&positions, index)?;
    // The table's own (empty) paragraph.
    let error = |error| failure(LeafError::PagesParagraphs(error));
    let mut edit = package.edit_section_paragraphs(section).map_err(error)?;
    edit.insert(Position::new(line), "").map_err(error)?;
    let (with_paragraph, paragraph_patch) = edit.commit().map_err(error)?.into_parts();
    let anchor = paragraph_end(&with_paragraph, section, line)?;
    let mut table = litchi_pages::table::creation::NewTable::new(rows, columns);
    if let Some(name) = request.name.take() {
        table = table.with_name(name);
    }
    for (row, column, value) in cells {
        table = table.with_cell(row, column, litchi_pages::table::values::Value::Text(value));
    }
    let error = |error| failure(LeafError::PagesTableCreation(error));
    let commit = with_paragraph
        .edit_body_table_creation()
        .insert(Position::new(anchor), table)
        .and_then(|edit| edit.commit())
        .map_err(error)?;
    let ordinal = commit.table().get();
    let (next, table_patch) = commit.into_parts();
    let mut chain = Chain::new(package.clone());
    push(
        &mut chain,
        with_paragraph,
        Patch::Paragraphs(paragraph_patch),
    );
    push(&mut chain, next, Patch::TableCreation(table_patch));
    let commit = finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )?;
    let path = Path::parse(&format!("/body/tbl[{}]", ordinal + 1))?.into_owned();
    Ok((commit, path))
}

/// The UTF-16 body position at the end of paragraph `(section, line)`:
/// the sections' texts are joined by one section-break unit in the body
/// storage.
fn paragraph_end(package: &Package, section: usize, line: usize) -> Result<usize> {
    let mut offset = 0_usize;
    for index in 0..section {
        offset += section_text(package, index).encode_utf16().count() + 1;
    }
    let value = section_text(package, section);
    for (index, paragraph) in value.split(is_break).enumerate() {
        offset += paragraph.encode_utf16().count();
        if index == line {
            return Ok(offset);
        }
        offset += 1;
    }
    Err(refusal(
        Code::PathNotFound,
        "the paragraph is no longer in its section",
    ))
}

/// Pages places every body note alike. The first note may select a
/// placement, and subsequent notes must agree with it.
fn add_note(
    file: &Iwork,
    package: &Package,
    parent: &Node<'_>,
    node: &NewNode<'_>,
    limits: &SemanticLimits,
) -> Result<(Commit, Path<'static>)> {
    if !matches!(node.placement(), None | Some(crate::Placement::End)) {
        return Err(refusal(
            Code::UnsupportedCapability,
            "Pages notes are anchored at the end of the selected paragraph",
        )
        .with_suggestion("omit the placement and select the paragraph that should hold the note"));
    }
    let endnote = node.kind_name().eq_ignore_ascii_case("endnote");
    let (element, group) = if endnote {
        ("endnote", "endnotes")
    } else {
        ("footnote", "footnotes")
    };
    let leaf = match parent.item().type_name() {
        "paragraph" => parent.item().leaf().map(|value| value as usize),
        name if name == group => {
            let (section, line) = paragraph_positions(file).last().copied().unwrap_or((0, 0));
            [section, line, 0, 0]
        },
        _ => {
            return Err(refusal(
                Code::InvalidArgument,
                "add the note to its paragraph or matching notes collection",
            ));
        },
    };
    let mut value = String::new();
    let mut mark = None;
    let mut scope = None;
    for (key, prop) in node.props().iter() {
        match key.as_str() {
            "text" => value = super::write::text(prop, "text")?.unwrap_or_default(),
            "mark" => mark = super::write::text(prop, "mark")?,
            "scope" if endnote => scope = super::write::text(prop, "scope")?,
            other => return Err(super::write::unwritable(element, other)),
        }
    }
    let settings_error = |error| failure(LeafError::PagesSettings(error));
    let kind = if endnote {
        match scope.as_deref() {
            Some("section") => NoteKind::SectionEndnotes,
            Some("document") => NoteKind::DocumentEndnotes,
            None if package.body_note_kind().map_err(settings_error)?
                == NoteKind::SectionEndnotes =>
            {
                NoteKind::SectionEndnotes
            },
            None => NoteKind::DocumentEndnotes,
            Some(_) => {
                return Err(refusal(
                    Code::InvalidValue,
                    "endnote scope must be document or section",
                ));
            },
        }
    } else {
        NoteKind::Footnotes
    };
    let end = paragraph_end(package, leaf[SECTION], leaf[LINE])?;
    let position = litchi_pages::footnote::body::Position::from_utf16_index(end)
        .map_err(|_| refusal(Code::OutOfRange, "the footnote anchor is outside the body"))?;
    let error = |error| failure(LeafError::PagesFootnotes(error));
    let mut chain = Chain::new(package.clone());
    let settings = package.prepare_body_notes(kind).map_err(settings_error)?;
    // Both patches retain the same intermediate package. Charge it once
    // when the formatter changes and the original snapshot cannot be reused.
    let intermediate = if settings.patch().is_noop() {
        0
    } else {
        let (next, patch) = settings.into_parts();
        let size = super::write::snapshot_size(&Owner::Pages(next.clone()))?;
        bound(LimitKind::SnapshotBytes, size, limits.max_snapshot_bytes())?;
        push(&mut chain, next, Patch::Settings(patch));
        size
    };
    let commit = chain
        .package
        .insert_body_footnote(position, &value, mark.as_deref())
        .map_err(error)?;
    let patch = commit.patch().clone();
    let next = commit.into_package();
    let ordinal = next
        .body_footnotes()
        .map_err(|error| failure(LeafError::Pages(error)))?
        .iter()
        .position(|footnote| footnote.position == position)
        .ok_or_else(|| refusal(Code::InternalError, "the added footnote is missing"))?;
    if next.body_note_kind().map_err(settings_error)? != kind {
        return Err(refusal(
            Code::InternalError,
            "the added note has the wrong placement",
        ));
    }
    push(&mut chain, next, Patch::Footnotes(patch));
    let mut commit = finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )?;
    commit.snapshot_bytes = commit.snapshot_bytes.saturating_add(intermediate);
    bound(
        LimitKind::SnapshotBytes,
        commit.snapshot_bytes,
        limits.max_snapshot_bytes(),
    )?;
    let path = Path::parse(&format!("/{group}/{element}[{}]", ordinal + 1))?.into_owned();
    Ok((commit, path))
}

/// Remove paragraphs and body tables.
pub(crate) fn remove(
    file: &Iwork,
    package: &Package,
    target: &TargetArg<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let nodes = resolve::<Pages>(file, target, limits.max_expanded_targets())?;
    let mut tables = Vec::new();
    let mut footnotes = Vec::new();
    let mut sections = Vec::new();
    let mut lines: BTreeMap<usize, Vec<usize>> = BTreeMap::new();
    for node in &nodes {
        let leaf = node.item().leaf().map(|value| value as usize);
        match node.item().type_name() {
            "paragraph" => lines.entry(leaf[SECTION]).or_default().push(leaf[LINE]),
            "table" => tables.push(leaf[0]),
            "footnote" | "endnote" => footnotes.push(leaf[0]),
            "section" => sections.push(leaf[SECTION]),
            _ => return Err(element_refusal("remove", node)),
        }
    }
    bound(LimitKind::Operations, nodes.len(), limits.max_operations())?;
    // A paragraph whose every anchor is a body table goes with its tables;
    // one that anchors anything else stays refused by the leaf paragraph
    // transaction.
    for (section, targets) in &lines {
        let mut anchored = None;
        for line in targets {
            let raw = raw_paragraph(package, *section, *line)?;
            let anchors = raw
                .chars()
                .filter(|character| matches!(character, '\u{fffc}' | '\u{000e}'))
                .count();
            if anchors == 0 {
                continue;
            }
            let per_paragraph = match &anchored {
                Some(per_paragraph) => per_paragraph,
                None => anchored.insert(
                    package
                        .section_paragraph_tables(*section)
                        .map_err(|error| failure(LeafError::PagesParagraphs(error)))?,
                ),
            };
            let owned = per_paragraph.get(*line).map_or(&[][..], Vec::as_slice);
            if owned.len() == anchors {
                tables.extend(owned.iter().map(|position| position.get()));
            }
        }
    }
    tables.sort_unstable();
    tables.dedup();
    let mut chain = Chain::new(package.clone());
    // Tables first, from the last: each deletion leaves the earlier
    // tables' catalog positions and every paragraph's line in place.
    for table in tables.iter().rev() {
        let error = |error| failure(LeafError::PagesTableDeletion(error));
        let commit = chain
            .package
            .edit_body_table_deletion()
            .remove(BodyTableSelector::index(*table))
            .and_then(|edit| edit.commit())
            .map_err(error)?;
        let patch = commit.patch().clone();
        let next = commit.into_package();
        push(&mut chain, next, Patch::TableDeletion(patch));
    }
    // Footnotes from the last: each removal leaves the earlier ones'
    // positions in place.
    footnotes.sort_unstable();
    footnotes.dedup();
    for footnote in footnotes.iter().rev() {
        let error = |error| failure(LeafError::PagesFootnotes(error));
        let edit = chain
            .package
            .edit_body_footnote(litchi_pages::footnote::body::Selector::index(*footnote))
            .map_err(error)?;
        let mut edit = edit;
        edit.clear();
        let commit = edit.commit().map_err(error)?;
        let patch = commit.patch().clone();
        push(&mut chain, commit.into_package(), Patch::Footnotes(patch));
    }
    for (section, mut targets) in lines {
        targets.sort_unstable();
        targets.dedup();
        let error = |error| failure(LeafError::PagesParagraphs(error));
        let mut edit = chain
            .package
            .edit_section_paragraphs(section)
            .map_err(error)?;
        for line in targets.iter().rev() {
            edit.remove(Position::new(*line)).map_err(error)?;
        }
        let commit = edit.commit().map_err(error)?;
        let (next, patch) = commit.into_parts();
        push(&mut chain, next, Patch::Paragraphs(patch));
    }
    // Sections last, from the last: each removal keeps its text in the
    // preceding section and the earlier sections' positions.
    sections.sort_unstable();
    sections.dedup();
    for section in sections.iter().rev() {
        let error = |error| failure(LeafError::PagesSectionLifecycle(error));
        let commit = chain
            .package
            .edit_section_lifecycle()
            .remove(*section)
            .map_err(error)?
            .commit()
            .map_err(error)?;
        let (next, patch) = commit.into_parts();
        push(&mut chain, next, Patch::SectionLifecycle(patch));
    }
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        nodes.len(),
        limits,
    )
}

/// The raw text (with anchors) of the paragraph at `(section, line)`.
fn raw_paragraph(package: &Package, section: usize, line: usize) -> Result<String> {
    let paragraphs = package
        .section_paragraphs(section)
        .map_err(|error| failure(LeafError::PagesParagraphs(error)))?;
    paragraphs
        .get(line)
        .map(|value| (*value).to_owned())
        .ok_or_else(|| {
            refusal(
                Code::PathNotFound,
                "the paragraph is no longer in its section",
            )
        })
}

/// The refusal of moving a paragraph that anchors an object across
/// sections.
fn anchored() -> crate::Error {
    failure(LeafError::PagesParagraphs(
        litchi_pages::section::paragraphs::Error::Refused(
            litchi_pages::section::paragraphs::Refusal::AnchoredParagraph,
        ),
    ))
}

/// Move one paragraph among the body's paragraphs.
pub(crate) fn move_to(
    file: &Iwork,
    package: &Package,
    path: &PathArg<'_>,
    placement: &crate::Placement<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let node = paragraph_at(file, path)?;
    let leaf = node.item().leaf().map(|value| value as usize);
    let (section, line) = (leaf[SECTION], leaf[LINE]);
    let positions = paragraph_positions(file);
    let from = positions
        .iter()
        .position(|position| *position == (section, line))
        .ok_or_else(|| refusal(Code::InternalError, "the paragraph is missing"))?;
    let to = super::write::destination(from, positions.len(), placement, |anchor| {
        let anchor = paragraph_at(file, anchor)?;
        let leaf = anchor.item().leaf();
        positions
            .iter()
            .position(|position| *position == (leaf[0] as usize, leaf[1] as usize))
            .ok_or_else(|| refusal(Code::InternalError, "the anchor paragraph is missing"))
    })?;
    let mut rest = positions.clone();
    rest.remove(from);
    let (target_section, target_line) = match rest.get(to) {
        Some(&(other, other_line)) => {
            let adjusted = if other == section && other_line > line {
                other_line - 1
            } else {
                other_line
            };
            (other, adjusted)
        },
        None => {
            let last = rest.last().map_or(section, |position| position.0);
            let lines = rest.iter().filter(|(s, _)| *s == last).count();
            (last, lines)
        },
    };
    let error = |error| failure(LeafError::PagesParagraphs(error));
    let mut chain = Chain::new(package.clone());
    if target_section == section {
        let mut edit = package.edit_section_paragraphs(section).map_err(error)?;
        edit.relocate(Position::new(line), Position::new(target_line))
            .map_err(error)?;
        let (next, patch) = edit.commit().map_err(error)?.into_parts();
        push(&mut chain, next, Patch::Paragraphs(patch));
    } else {
        let value = raw_paragraph(package, section, line)?;
        if value.contains(is_anchor) {
            return Err(anchored());
        }
        let mut edit = package.edit_section_paragraphs(section).map_err(error)?;
        edit.remove(Position::new(line)).map_err(error)?;
        let (next, patch) = edit.commit().map_err(error)?.into_parts();
        push(&mut chain, next, Patch::Paragraphs(patch));
        let mut edit = chain
            .package
            .edit_section_paragraphs(target_section)
            .map_err(error)?;
        edit.insert(Position::new(target_line), &value)
            .map_err(error)?;
        let (next, patch) = edit.commit().map_err(error)?.into_parts();
        push(&mut chain, next, Patch::Paragraphs(patch));
    }
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )
}

/// Exchange two paragraphs.
pub(crate) fn swap(
    file: &Iwork,
    package: &Package,
    left: &PathArg<'_>,
    right: &PathArg<'_>,
    limits: &SemanticLimits,
) -> Result<Commit> {
    let left = paragraph_at(file, left)?
        .item()
        .leaf()
        .map(|value| value as usize);
    let right = paragraph_at(file, right)?
        .item()
        .leaf()
        .map(|value| value as usize);
    let error = |error| failure(LeafError::PagesParagraphs(error));
    let mut chain = Chain::new(package.clone());
    if left[SECTION] == right[SECTION] {
        let mut edit = package
            .edit_section_paragraphs(left[SECTION])
            .map_err(error)?;
        edit.swap(Position::new(left[LINE]), Position::new(right[LINE]))
            .map_err(error)?;
        let (next, patch) = edit.commit().map_err(error)?.into_parts();
        push(&mut chain, next, Patch::Paragraphs(patch));
    } else {
        let first = raw_paragraph(package, left[SECTION], left[LINE])?;
        let second = raw_paragraph(package, right[SECTION], right[LINE])?;
        if first.contains(is_anchor) || second.contains(is_anchor) {
            return Err(anchored());
        }
        let mut pending = Pending::default();
        pending.stage(left[SECTION], left[LINE], second);
        pending.stage(right[SECTION], right[LINE], first);
        pending.flush(&mut chain)?;
    }
    finish(
        file,
        chain.changed,
        Owner::Pages(chain.package),
        chain.patches,
        1,
        limits,
    )
}

// ---------------------------------------------------------------------------
// Batch coalescing
// ---------------------------------------------------------------------------

/// One planned paragraph text set: its section, line and text.
#[derive(Debug)]
pub(crate) struct Planned {
    section: usize,
    line: usize,
    text: String,
}

/// Plan `set(target, props)` for a coalesced run: a direct path to a
/// paragraph and exactly one `text` property. Anything else is `None` (it
/// runs on its own).
///
/// # Errors
///
/// A paragraph value that contains a paragraph separator.
pub(crate) fn plan(
    file: &Iwork,
    target: &TargetArg<'_>,
    props: &Props<'_>,
) -> Result<Option<Planned>> {
    let Some(path) = target.path() else {
        return Ok(None);
    };
    let mut props_iter = props.iter();
    let (Some((key, value)), None) = (props_iter.next(), props_iter.next()) else {
        return Ok(None);
    };
    if key.as_str() != "text" || is_metadata(target) {
        return Ok(None);
    }
    if let Some(package) = file.pages() {
        require_body(package)?;
    }
    if let Some(found) = direct_paragraph(file, path.path()) {
        let Some((section, line)) = found else {
            // Past the last paragraph: the ordinary path reports it.
            return Ok(None);
        };
        return Ok(Some(Planned {
            section,
            line,
            text: paragraph_text(value)?,
        }));
    }
    if file.checked_tree().is_err() {
        return Ok(None);
    }
    let Ok(node) = crate::path::resolve::get(&super::Nav::<Pages>::new(file), path) else {
        return Ok(None);
    };
    if node.item().type_name() != "paragraph" {
        return Ok(None);
    }
    let leaf = node.item().leaf().map(|value| value as usize);
    Ok(Some(Planned {
        section: leaf[SECTION],
        line: leaf[LINE],
        text: paragraph_text(value)?,
    }))
}

/// The `(section, line)` of the paragraph `/body/p[N]` names, from each
/// section's paragraph count rather than the object tree: a coalesced run
/// of sets on a large document otherwise builds the whole tree, with a
/// text copy and properties per paragraph, before its first set. `None`
/// for any other spelling (it resolves through the tree); `Some(None)`
/// when the document has fewer than N paragraphs.
///
/// The tree lists each section's native paragraphs in section
/// order under the body, ahead of the tables, so the N-th paragraph child
/// of the body is the N-th line overall; the test
/// `direct_paragraphs_match_the_tree` compares the two.
fn direct_paragraph(file: &Iwork, path: &Path<'_>) -> Option<Option<(usize, usize)>> {
    let [body, paragraph] = path.steps() else {
        return None;
    };
    if !path.is_absolute()
        || body.name() != "body"
        || !body.predicates().is_empty()
        || paragraph.name() != "p"
    {
        return None;
    }
    let index = paragraph.index()?.get();
    let package = file.pages()?;
    // Page-layout documents can retain an inactive first section. It
    // contributes no paragraph children to the public body path.
    if !package.body_is_enabled().ok()? {
        return Some(None);
    }
    let starts = file.paragraph_starts(|| paragraph_starts(package));
    let (&total, sections) = starts.split_last()?;
    if index >= total {
        return Some(None);
    }
    // The last section whose first paragraph is at or before `index`.
    let section = sections
        .partition_point(|&start| start <= index)
        .checked_sub(1)?;
    Some(Some((section, index - sections[section])))
}

/// The global index of each section's first paragraph, then the total.
fn paragraph_starts(package: &Package) -> Box<[usize]> {
    let sections = package.sections().len();
    let mut starts = Vec::with_capacity(sections + 1);
    let mut total = 0_usize;
    for index in 0..sections {
        starts.push(total);
        let lines = match package.section_text(index) {
            Ok(text) => line_count(text),
            Err(_) => line_count(&section_text(package, index)),
        };
        total = total.saturating_add(lines);
    }
    starts.push(total);
    starts.into_boxed_slice()
}

/// Include empty paragraphs before, between and after native breaks.
fn line_count(text: &str) -> usize {
    text.split(is_break).count()
}

/// Consecutive paragraph text sets of one transaction, published as one
/// leaf paragraph transaction per section (a single splice when the change
/// consumes no object anchor).
#[derive(Debug)]
pub(crate) struct Run {
    base: Iwork,
    pending: Pending,
    limits: SemanticLimits,
    first_index: Option<usize>,
    operations: usize,
}

impl Run {
    /// A run over the immutable handle `base`.
    pub(crate) fn new(base: &Iwork, limits: &SemanticLimits) -> Self {
        Self {
            base: base.clone(),
            pending: Pending::default(),
            limits: *limits,
            first_index: None,
            operations: 0,
        }
    }

    /// The transaction item index of the run's first set.
    pub(crate) const fn first_index(&self) -> Option<usize> {
        self.first_index
    }

    /// Stage one planned set.
    ///
    /// # Errors
    ///
    /// The transaction operation limit.
    pub(crate) fn stage(&mut self, plan: Planned, index: usize) -> Result<bool> {
        let operations = self.operations.saturating_add(1);
        bound(
            LimitKind::Operations,
            operations,
            self.limits.max_operations(),
        )?;
        self.pending.stage(plan.section, plan.line, plan.text);
        self.operations = operations;
        self.first_index.get_or_insert(index);
        Ok(true)
    }

    /// Commit the run: one leaf transaction per touched section.
    ///
    /// # Errors
    ///
    /// The leaf's refusal or the snapshot limit.
    pub(crate) fn commit(mut self) -> Result<(Iwork, Commit)> {
        let Some(package) = self.base.pages().cloned() else {
            return Err(refusal(
                Code::InternalError,
                "the Pages run lost its package",
            ));
        };
        let mut chain = Chain::new(package);
        self.pending.flush(&mut chain)?;
        let commit = finish(
            &self.base,
            chain.changed,
            Owner::Pages(chain.package),
            chain.patches,
            self.operations,
            &self.limits,
        )?;
        Ok((self.base, commit))
    }
}

#[cfg(test)]
mod direct_tests {
    use super::{Pages, direct_paragraph};
    use crate::File;
    use crate::path::{IntoPath, Path};

    /// Every Pages fixture: `/body/p[N]` found from the section counts names
    /// the paragraph the tree resolves, for every N up to two past the end.
    #[test]
    fn direct_paragraphs_match_the_tree() {
        let directory =
            std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("../../test-data/iwork/pages");
        let mut checked = 0;
        let mut entries: Vec<_> = std::fs::read_dir(&directory)
            .expect("fixtures")
            .filter_map(|entry| entry.ok().map(|entry| entry.path()))
            .filter(|path| path.extension().is_some_and(|ext| ext == "pages"))
            .collect();
        entries.sort();
        for fixture in entries {
            let Ok(bytes) = std::fs::read(&fixture) else {
                continue;
            };
            let Ok(File::Pages(file)) = crate::open_bytes(bytes) else {
                continue;
            };
            let mut index = 1;
            loop {
                let text = format!("/body/p[{index}]");
                let path = Path::parse(&text).expect("path");
                let direct = direct_paragraph(&file, &path).expect("a direct spelling");
                let arg = text.as_str().into_path().expect("path");
                let tree = crate::path::resolve::get(&super::super::Nav::<Pages>::new(&file), &arg)
                    .ok()
                    .filter(|node| node.item().type_name() == "paragraph")
                    .map(|node| {
                        let leaf = node.item().leaf();
                        (leaf[0] as usize, leaf[1] as usize)
                    });
                assert_eq!(direct, tree, "{} {text}", fixture.display());
                checked += 1;
                if direct.is_none() {
                    break;
                }
                index += 1;
            }
            for other in ["/body/paragraph[1]", "/body/p", "/body[1]/p[1]", "/p[1]"] {
                let path = Path::parse(other).expect("path");
                assert!(direct_paragraph(&file, &path).is_none(), "{other}");
            }
        }
        assert!(checked > 20, "{checked}");
    }
}

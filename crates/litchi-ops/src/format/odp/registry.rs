//! The ODP write registry: one table per element kind, layered on the read
//! tables of [`super::spec`].

use super::spec::{
    CELL_BASE, CHARACTER_KEYS, FRAME_PROPS, GROUP_PROPS, NOTES_PROPS, PARAGRAPH_PROPS, RUN_PROPS,
    SHAPE_PROPS, SLIDE_PROPS, TABLE_BASE,
};
use crate::Code;
use crate::node::spec::{GapSpec, PropSpec, Subject};
use crate::registry::{Access, Alias, Entry};
use crate::value::ValueType;

/// The setters of the ODP write registry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Setter {
    /// A story's, paragraph's, run's, cell's or notes' text.
    Text,
    /// `draw:name` of an object or page.
    Name,
    /// `svg:x`.
    X,
    /// `svg:y`.
    Y,
    /// `svg:width`.
    Width,
    /// `svg:height`.
    Height,
    /// Stacking order.
    ZIndex,
    /// A graphic style property and any associated mode attributes.
    Graphic(litchi_odf_common::drawing::GraphicAttribute),
    Table(litchi_odp::scene::TableAttribute),
    Strike,
    Align,
    /// Bold, through a derived automatic style.
    Bold,
    /// Italic.
    Italic,
    /// Single underline.
    Underline,
    /// Font size.
    Size,
    /// Font colour.
    Color,
    /// Font family.
    Font,
}

const fn same_name(left: &str, right: &str) -> bool {
    let left = left.as_bytes();
    let right = right.as_bytes();
    if left.len() != right.len() {
        return false;
    }
    let mut index = 0;
    while index < left.len() {
        if !left[index].eq_ignore_ascii_case(&right[index]) {
            return false;
        }
        index += 1;
    }
    true
}

/// The registry entries of an element: its readable properties, the
/// writable ones marked with their setter (`names` selects which), and a
/// write-only `text` entry appended when `text` is set.
const fn write_entries<const N: usize>(
    readable: &[PropSpec],
    names: &[&str],
) -> [crate::registry::Entry<Setter>; N] {
    use crate::registry::{Access as WriteAccess, Constraint, Entry};

    let mut text_spec = PropSpec::new("text", ValueType::Text);
    text_spec.access.get = false;
    let text_entry = Entry {
        spec: text_spec,
        access: WriteAccess::Set(Setter::Text),
        constraint: Constraint::None,
        clear: true,
    };
    let mut entries = [text_entry; N];
    let mut index = 0;
    while index < readable.len() {
        entries[index] = Entry::read(readable[index]);
        let name = readable[index].name;
        let mut writable = false;
        let mut candidate = 0;
        while candidate < names.len() {
            if same_name(names[candidate], name) {
                writable = true;
            }
            candidate += 1;
        }
        if writable {
            let setter = if same_name(name, "text") {
                Setter::Text
            } else if same_name(name, "name") {
                Setter::Name
            } else if same_name(name, "x") {
                Setter::X
            } else if same_name(name, "y") {
                Setter::Y
            } else if same_name(name, "width") {
                Setter::Width
            } else if same_name(name, "height") {
                Setter::Height
            } else if same_name(name, "bold") {
                Setter::Bold
            } else if same_name(name, "italic") {
                Setter::Italic
            } else if same_name(name, "underline") {
                Setter::Underline
            } else if same_name(name, "size") {
                Setter::Size
            } else if same_name(name, "color") {
                Setter::Color
            } else {
                Setter::Font
            };
            entries[index].access = WriteAccess::Set(setter);
            if same_name(name, "text") {
                entries[index].clear = true;
            }
            if matches!(setter, Setter::Width | Setter::Height) {
                entries[index].constraint = Constraint::Length {
                    min: crate::value::Length::from_emu(0),
                    max: crate::value::Length::from_emu(i64::MAX),
                };
            }
            if matches!(setter, Setter::Name) {
                entries[index].constraint = Constraint::NotEmpty;
            }
        }
        index += 1;
    }
    entries
}

// The schema, navigator and writer share one set of descriptors.
// Keep just the setter beside each descriptor and reconstruct the entry
// for the requested property when the writer needs it.
struct Properties<const N: usize> {
    specs: [PropSpec; N],
    setters: [Option<Setter>; N],
}

const fn table_props<const N: usize>(
    base: &[PropSpec],
    names: &[&str],
    extra: &[(Setter, PropSpec)],
) -> Properties<N> {
    let mut entries = write_entries::<N>(base, names);
    let mut specs = [base[0]; N];
    let mut setters = [None; N];
    let mut i = 0;
    while i < N {
        let entry = &mut entries[i];
        if i >= base.len() && i < base.len() + extra.len() {
            let (setter, spec) = extra[i - base.len()];
            *entry = Entry::read(spec);
            entry.access = Access::Set(setter);
        } else if same_name(entry.spec.name, "zorder") {
            entry.access = Access::Set(Setter::ZIndex);
            entry.constraint = crate::registry::Constraint::Int {
                min: 0,
                max: u32::MAX as i64,
            };
        }
        specs[i] = entry.readable();
        if let Access::Set(setter) = entry.access {
            setters[i] = Some(setter);
        }
        i += 1;
    }
    Properties { specs, setters }
}

static TABLE: Properties<{ TABLE_BASE.len() + super::table::TABLE.len() }> =
    table_props(TABLE_BASE, GEOMETRY, super::table::TABLE);
static CELL: Properties<{ CELL_BASE.len() + super::table::CELL.len() + 1 }> =
    table_props(CELL_BASE, CHARACTER_KEYS, super::table::CELL);

pub(super) static TABLE_PROPS: &[PropSpec] = &TABLE.specs;
pub(super) static CELL_PROPS: &[PropSpec] = CELL.specs.split_at(CELL.specs.len() - 1).0;

const fn margin(name: &'static str, padding: &str) -> Alias {
    let mut entry = 0;
    while !same_name(CELL_PROPS[entry].name, padding) {
        entry += 1;
    }
    Alias { name, entry }
}

static MARGINS: &[Alias] = &[
    margin("margin", "padding"),
    margin("margin.left", "padding.left"),
    margin("margin.right", "padding.right"),
    margin("margin.top", "padding.top"),
    margin("margin.bottom", "padding.bottom"),
];

pub(super) fn table_setters(cell: bool) -> &'static [Option<Setter>] {
    if cell { &CELL.setters } else { &TABLE.setters }
}

pub(super) fn table_entry(cell: bool, key: &str) -> crate::Result<(usize, Entry<Setter>)> {
    let (specs, aliases): (&[PropSpec], &[Alias]) = if cell {
        (&CELL.specs, MARGINS)
    } else {
        (TABLE_PROPS, &[])
    };
    let index = specs
        .iter()
        .position(|p| key.eq_ignore_ascii_case(p.name))
        .or_else(|| {
            aliases
                .iter()
                .find(|a| key.eq_ignore_ascii_case(a.name))
                .map(|a| a.entry)
        })
        .ok_or_else(|| {
            let error = crate::Error::new(
                Code::UnsupportedProperty,
                "the element has no such property",
            );
            let spellings = specs
                .iter()
                .map(|p| (p.name, p.name))
                .chain(aliases.iter().map(|a| (a.name, specs[a.entry].name)));
            match crate::value::suggest::nearest_keyed(key, spellings) {
                Some(name) => error.with_suggestion(format!("did you mean '{name}'?")),
                None => error,
            }
        })?;
    let spec = specs[index];
    Ok((
        index,
        Entry {
            spec,
            access: table_setters(cell)[index].map_or(Access::ReadOnly, Access::Set),
            constraint: spec.admission.constraint,
            clear: spec.admission.clear,
        },
    ))
}

const GEOMETRY: &[&str] = &["name", "x", "y", "width", "height"];

/// A shape's geometry and the character formatting of its whole text.
const SHAPE_WRITABLE: &[&str] = &[
    "name",
    "x",
    "y",
    "width",
    "height",
    "bold",
    "italic",
    "underline",
    "size",
    "color",
    "font",
];

/// Notes text and the character formatting of the whole notes story.
const NOTES_WRITABLE: &[&str] = &[
    "text",
    "bold",
    "italic",
    "underline",
    "size",
    "color",
    "font",
];

const SLIDE_WRITE_COUNT: usize = SLIDE_PROPS.len();
const SHAPE_WRITE_COUNT: usize = SHAPE_PROPS.len() + 1;
const FRAME_WRITE_COUNT: usize = FRAME_PROPS.len();
const GROUP_WRITE_COUNT: usize = GROUP_PROPS.len();
const PARAGRAPH_WRITE_COUNT: usize = PARAGRAPH_PROPS.len() + 1;
const RUN_WRITE_COUNT: usize = RUN_PROPS.len() + 1;
const NOTES_WRITE_COUNT: usize = NOTES_PROPS.len();

pub(crate) const SLIDE_WRITE_TABLE: crate::registry::Table<Setter, SLIDE_WRITE_COUNT, 0> =
    crate::registry::Table::new(write_entries(SLIDE_PROPS, &["name"]), []);
pub(crate) static SHAPE_WRITE_TABLE: crate::registry::Table<Setter, SHAPE_WRITE_COUNT, 0> = {
    use crate::registry::{Access, Constraint};
    let mut entries = write_entries::<SHAPE_WRITE_COUNT>(SHAPE_PROPS, SHAPE_WRITABLE);
    let mut i = 0;
    while i < entries.len() {
        let entry = &mut entries[i];
        if same_name(entry.spec.name, "zorder") {
            entry.access = Access::Set(Setter::ZIndex);
            entry.constraint = Constraint::Int {
                min: 0,
                max: u32::MAX as i64,
            };
        } else if i >= super::spec::SHAPE_BASE.len() && i < SHAPE_PROPS.len() {
            let attr = super::graphic::SHAPE[i - super::spec::SHAPE_BASE.len()].0;
            entry.access = Access::Set(Setter::Graphic(attr));
            if matches!(entry.spec.ty, ValueType::Number) {
                entry.constraint = Constraint::Number { min: 0., max: 1. };
            }
        }
        if let Access::Set(setter) = entry.access {
            entry.access = Access::SetAndAdd(setter);
        }
        i += 1;
    }
    crate::registry::Table::new(entries, [])
};
pub(crate) const FRAME_WRITE_TABLE: crate::registry::Table<Setter, FRAME_WRITE_COUNT, 0> =
    crate::registry::Table::new(write_entries(FRAME_PROPS, GEOMETRY), []);
pub(crate) const GROUP_WRITE_TABLE: crate::registry::Table<Setter, GROUP_WRITE_COUNT, 0> =
    crate::registry::Table::new(write_entries(GROUP_PROPS, &["name"]), []);
pub(crate) const PARAGRAPH_WRITE_TABLE: crate::registry::Table<Setter, PARAGRAPH_WRITE_COUNT, 0> =
    crate::registry::Table::new(write_entries(PARAGRAPH_PROPS, CHARACTER_KEYS), []);
pub(crate) const RUN_WRITE_TABLE: crate::registry::Table<Setter, RUN_WRITE_COUNT, 0> =
    crate::registry::Table::new(write_entries(RUN_PROPS, CHARACTER_KEYS), []);
pub(crate) const NOTES_WRITE_TABLE: crate::registry::Table<Setter, NOTES_WRITE_COUNT, 0> =
    crate::registry::Table::new(write_entries(NOTES_PROPS, NOTES_WRITABLE), []);

pub(crate) const SLIDE_CAPABILITY_PROPS: &[PropSpec] = &SLIDE_WRITE_TABLE.readable();
static PLACEHOLDER_CAPABILITY_PROPS: &[PropSpec] = &{
    let mut props = SHAPE_WRITE_TABLE.readable();
    let mut i = 0;
    while i < props.len() {
        props[i].access.add = false;
        i += 1;
    }
    props
};
pub(crate) static SHAPE_CAPABILITY_PROPS: &[PropSpec] = &SHAPE_WRITE_TABLE.readable();
pub(crate) const FRAME_CAPABILITY_PROPS: &[PropSpec] = &FRAME_WRITE_TABLE.readable();
pub(crate) const GROUP_CAPABILITY_PROPS: &[PropSpec] = &GROUP_WRITE_TABLE.readable();
pub(crate) const PARAGRAPH_CAPABILITY_PROPS: &[PropSpec] = &PARAGRAPH_WRITE_TABLE.readable();
pub(crate) const RUN_CAPABILITY_PROPS: &[PropSpec] = &RUN_WRITE_TABLE.readable();
pub(crate) const NOTES_CAPABILITY_PROPS: &[PropSpec] = &NOTES_WRITE_TABLE.readable();

static CONNECTOR_CAPABILITY_PROPS: &[PropSpec] = &super::spec::extend::<
    _,
    { super::spec::CONNECTOR_PROPS.len() },
>(GROUP_CAPABILITY_PROPS, super::spec::ENDPOINTS);

/// The capability property table of an element, by canonical name.
pub(crate) fn capability_props(name: &str) -> Option<&'static [PropSpec]> {
    Some(match name {
        "slide" => SLIDE_CAPABILITY_PROPS,
        "shape" => SHAPE_CAPABILITY_PROPS,
        "placeholder" => PLACEHOLDER_CAPABILITY_PROPS,
        "picture" | "chart" | "ole" | "media" => FRAME_CAPABILITY_PROPS,
        "table" => TABLE_PROPS,
        "group" => GROUP_CAPABILITY_PROPS,
        "connector" => CONNECTOR_CAPABILITY_PROPS,
        "paragraph" => PARAGRAPH_CAPABILITY_PROPS,
        "run" => RUN_CAPABILITY_PROPS,
        "tc" => &CELL.specs,
        "notes" => NOTES_CAPABILITY_PROPS,
        _ => return None,
    })
}

/// The canonical names of elements with a set handler.
pub(crate) const SETTABLE: &[&str] = &[
    "presentation",
    "slide",
    "shape",
    "placeholder",
    "picture",
    "table",
    "chart",
    "ole",
    "media",
    "group",
    "connector",
    "paragraph",
    "run",
    "tc",
    "notes",
    "hyperlink",
];

/// The canonical names of elements `add` creates.
pub(crate) const ADDABLE: &[&str] = &["slide", "shape", "paragraph", "hyperlink", "linebreak"];

/// The canonical names of elements `remove` deletes.
pub(crate) const REMOVABLE: &[&str] = &[
    "slide",
    "shape",
    "placeholder",
    "picture",
    "table",
    "chart",
    "ole",
    "media",
    "group",
    "connector",
    "paragraph",
    "run",
    "hyperlink",
    "linebreak",
    "video",
    "audio",
    "equation",
];

const fn operation_gap(
    verb: &'static str,
    element: &'static str,
    context: &'static str,
    follow_up: &'static str,
    reason: &'static str,
) -> GapSpec {
    GapSpec {
        subject: Subject::OperationWire {
            verb,
            element,
            context,
        },
        code: Code::UnsupportedCapability,
        follow_up,
        reason,
    }
}

/// The ODP write contexts the adapter refuses.
pub(crate) static WRITE_GAPS: [GapSpec; 10] = [
    operation_gap(
        "set",
        "run",
        "field-run",
        "ODP field editing",
        "page-number, date and other field runs are computed by the producer and refuse text",
    ),
    operation_gap(
        "set",
        "shape",
        "character-format",
        "ODP inherited shape formatting",
        "bold, italic, underline, size, colour and font are set on paragraphs, runs (links and fields included), and on a shape, table cell or notes story as a whole (each paragraph and every run that overrides the value); reads resolve the node's style chain through the common styles of styles.xml but not a shape's graphic or presentation style, and text sets write plain paragraphs in the first paragraph's style",
    ),
    operation_gap(
        "set",
        "shape",
        "non-paragraph-story",
        "ODP rich text boxes",
        "a whole-story text set refuses a text box that holds drawing objects or other non-paragraph children; set paragraphs or runs instead",
    ),
    operation_gap(
        "add",
        "shape",
        "positioned-insert",
        "ODP z-order insertion",
        "new text boxes are appended at the end of the slide's objects; move them afterwards",
    ),
    operation_gap(
        "add",
        "shape",
        "picture-table-chart",
        "ODP media and table creation",
        "only text boxes are added; pictures, tables, charts and media need package resources the scene splice does not author",
    ),
    operation_gap(
        "move",
        "paragraph",
        "story-reorder",
        "ODP paragraph ordering",
        "paragraphs, runs, rows and cells are not moved or swapped; slides and top-level slide objects are",
    ),
    operation_gap(
        "remove",
        "slide",
        "referenced-page",
        "ODP reference rewriting",
        "a slide (or a renamed slide) whose name links, custom shows or other markup reference is refused rather than leaving a dangling reference",
    ),
    operation_gap(
        "remove",
        "shape",
        "referenced-object",
        "ODP reference rewriting",
        "an object whose draw:id or xml:id animations or other markup reference is refused; notes-page objects are not removed",
    ),
    operation_gap(
        "get",
        "metadata",
        "path-read",
        "File::metadata(); /metadata node reads with the shared metadata vocabulary",
        "`set(\"/metadata\", ..)` writes meta.xml; the path is set-only, and reads go through File::metadata() and the root node's properties",
    ),
    operation_gap(
        "set",
        "presentation",
        "extended-metadata",
        "ODF user-defined and statistics metadata",
        "/metadata writes title, subject, description, author, lastModifiedBy, language and keywords through the ODF metadata family; dates, statistics and custom.<name> are refused",
    ),
];

const _: () = {
    let mut index = 0;
    while index < WRITE_GAPS.len() {
        assert!(crate::node::spec::gap_valid(&WRITE_GAPS[index]));
        index += 1;
    }
};

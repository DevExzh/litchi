//! The ODP write registry: one table per element kind, layered on the read
//! tables of [`super::spec`].

use super::spec::{
    CELL_BASE, CHARACTER_KEYS, FRAME_PROPS, GROUP_PROPS, NOTES_PROPS, PARAGRAPH_PROPS, RUN_PROPS,
    SHAPE_PROPS, SLIDE_PROPS, TABLE_BASE,
};
use crate::Code;
use crate::node::spec::{GapSpec, PropSpec, Subject};
use crate::registry::{Access, Alias, Constraint, Entry};
use crate::value::ValueType;

/// The setters of the ODP write registry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Setter {
    /// A story's, paragraph's, run's, cell's or notes' text.
    Text,
    /// `draw:name` of an object or page.
    Name,
    Page(super::slide::Setting),
    Connector(u8),
    Members,
    Ungroup,
    Alt,
    Label(usize),
    Source,
    Crop(u8),
    Link,
    /// `svg:x`.
    X,
    /// `svg:y`.
    Y,
    /// `svg:width`.
    Width,
    /// `svg:height`.
    Height,
    /// Turn and mirrors, in the order of `placement::KEYS`.
    Placement(u8),
    /// Stacking order.
    ZIndex,
    /// A graphic style property and any associated mode attributes.
    Graphic(litchi_odf_common::drawing::GraphicAttribute),
    Table(litchi_odp::scene::TableAttribute),
    Span(u8),
    Comment(usize),
    Slide(usize),
    Placeholder,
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
    Style(litchi_odp::scene::TextAttribute),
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
) -> [Entry<Setter>; N] {
    let mut text_spec = PropSpec::new("text", ValueType::Text);
    text_spec.access.get = false;
    let text_entry = Entry {
        spec: text_spec,
        access: Access::Set(Setter::Text),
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
            entries[index].access = Access::Set(setter);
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

// Style setters occupy the same indices as the appended read properties.
const fn text_entries<const N: usize>(
    props: &[PropSpec],
    writable: &[&str],
    offset: usize,
    styles: &[(Setter, PropSpec)],
) -> [Entry<Setter>; N] {
    let mut entries = write_entries(props, writable);
    let mut i = 0;
    while i < styles.len() {
        entries[offset + i].access = Access::Set(styles[i].0);
        i += 1;
    }
    entries
}

// The schema, navigator and writer share one set of descriptors.
// Keep just the setter beside each descriptor and reconstruct the entry
// for the requested property when the writer needs it.
struct Properties<const N: usize, const A: usize> {
    index: crate::registry::PropertyIndex<N, A>,
    specs: [PropSpec; N],
    setters: [Option<Setter>; N],
}

const fn table_props<const N: usize, const A: usize>(
    base: &[PropSpec],
    names: &[&str],
    extra: &[(Setter, PropSpec)],
    aliases: [(&'static str, &str); A],
) -> Properties<N, A> {
    let mut entries = write_entries::<N>(base, names);
    let mut i = 0;
    while i < N {
        let entry = &mut entries[i];
        if i >= base.len() && i < base.len() + extra.len() {
            let (setter, spec) = extra[i - base.len()];
            *entry = Entry::read(spec);
            entry.access = Access::Set(setter);
            if matches!(setter, Setter::Span(_)) {
                entry.spec.access.get = false;
            }
        } else if same_name(entry.spec.name, "colSpan") || same_name(entry.spec.name, "rowSpan") {
            entry.access = Access::Set(Setter::Span(i as u8));
        } else if same_name(entry.spec.name, "zorder") {
            entry.access = Access::Set(Setter::ZIndex);
            entry.constraint = Constraint::Int {
                min: 0,
                max: u32::MAX as i64,
            };
        }
        i += 1;
    }
    let mut keys = [Alias { name: "", entry: 0 }; A];
    let mut i = 0;
    while i < A {
        let (name, canonical) = aliases[i];
        let mut entry = 0;
        while !same_name(entries[entry].spec.name, canonical) {
            entry += 1;
        }
        keys[i] = Alias { name, entry };
        i += 1;
    }
    compact(entries, keys)
}

const fn compact<const N: usize, const A: usize>(
    entries: [Entry<Setter>; N],
    keys: [Alias; A],
) -> Properties<N, A> {
    let mut setters = [None; N];
    let mut i = 0;
    while i < N {
        if let Access::Set(setter) | Access::SetAndAdd(setter) | Access::Add(setter) =
            entries[i].access
        {
            setters[i] = Some(setter);
        }
        i += 1;
    }
    let table = crate::registry::Table::new(entries, keys);
    Properties {
        specs: table.readable(),
        setters,
        index: table.index,
    }
}

static TABLE: Properties<{ TABLE_BASE.len() + super::table::TABLE.len() }, 0> =
    table_props(TABLE_BASE, GEOMETRY, super::table::TABLE, []);
static CELL: Properties<{ CELL_BASE.len() + super::table::CELL.len() + 1 }, 5> = table_props(
    CELL_BASE,
    CHARACTER_KEYS,
    super::table::CELL,
    [
        ("margin", "padding"),
        ("margin.left", "padding.left"),
        ("margin.right", "padding.right"),
        ("margin.top", "padding.top"),
        ("margin.bottom", "padding.bottom"),
    ],
);

pub(super) static TABLE_PROPS: &[PropSpec] = &TABLE.specs;
pub(super) static CELL_PROPS: &[PropSpec] = CELL.specs.split_at(CELL.specs.len() - 3).0;

pub(super) fn table_setters(cell: bool) -> &'static [Option<Setter>] {
    if cell { &CELL.setters } else { &TABLE.setters }
}

pub(super) fn property_entry(
    kind: super::Kind,
    key: &str,
) -> crate::Result<(usize, Entry<Setter>)> {
    use super::Kind;
    let (specs, setters): (&[PropSpec], &[Option<Setter>]) = match kind {
        Kind::Chart | Kind::Ole => (&EMBEDDED.specs, &EMBEDDED.setters),
        Kind::Picture => (&PICTURE.specs, &PICTURE.setters),
        Kind::Connector => (&CONNECTOR.specs, &CONNECTOR.setters),
        Kind::Slide => (&SLIDE.specs, &SLIDE.setters),
        Kind::Cell => (&CELL.specs, &CELL.setters),
        Kind::Table => (&TABLE.specs, &TABLE.setters),
        Kind::Paragraph => (&PARAGRAPH.specs, &PARAGRAPH.setters),
        Kind::Comment => (&COMMENT.specs, &COMMENT.setters),
        Kind::Notes => (&NOTES.specs, &NOTES.setters),
        Kind::Run => (&RUN.specs, &RUN.setters),
        _ => (&SHAPE.specs, &SHAPE.setters),
    };
    let name = |i: usize| specs[i].name;
    let key = if kind == Kind::Connector && key.eq_ignore_ascii_case("startIdx") {
        "fromIdx"
    } else if kind == Kind::Connector && key.eq_ignore_ascii_case("endIdx") {
        "toIdx"
    } else {
        key
    };
    let index = match kind {
        Kind::Chart | Kind::Ole => EMBEDDED.index.resolve(key, &name),
        Kind::Picture => PICTURE.index.resolve(key, &name),
        Kind::Connector => CONNECTOR.index.resolve(key, &name),
        Kind::Slide => SLIDE.index.resolve(key, &name),
        Kind::Cell => CELL.index.resolve(key, &name),
        Kind::Table => TABLE.index.resolve(key, &name),
        Kind::Paragraph => PARAGRAPH.index.resolve(key, &name),
        Kind::Comment => COMMENT.index.resolve(key, &name),
        Kind::Notes => NOTES.index.resolve(key, &name),
        Kind::Run => RUN.index.resolve(key, &name),
        _ => SHAPE.index.resolve(key, &name),
    }?;
    let spec = specs[index];
    let access = match setters[index] {
        Some(setter) if !spec.access.set => Access::Add(setter),
        Some(setter) if spec.access.add => Access::SetAndAdd(setter),
        Some(setter) => Access::Set(setter),
        None => Access::ReadOnly,
    };
    Ok((
        index,
        Entry {
            spec,
            access,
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

const SLIDE_WRITE_COUNT: usize = SLIDE_PROPS.len() + super::slide::SETTINGS.len();
const SHAPE_WRITE_COUNT: usize = SHAPE_PROPS.len() + super::placement::KEYS.len() + 1;
const FRAME_WRITE_COUNT: usize = FRAME_PROPS.len();
const GROUP_WRITE_COUNT: usize = GROUP_PROPS.len() + 2;
const PARAGRAPH_WRITE_COUNT: usize = PARAGRAPH_PROPS.len() + 1;
const RUN_WRITE_COUNT: usize = RUN_PROPS.len() + 1;
const NOTES_WRITE_COUNT: usize = NOTES_PROPS.len();

static SLIDE: Properties<SLIDE_WRITE_COUNT, 0> = {
    let mut entries = write_entries::<SLIDE_WRITE_COUNT>(SLIDE_PROPS, &["name"]);
    let mut i = SLIDE_PROPS.len();
    while i < entries.len() {
        let (setter, spec) = super::slide::SETTINGS[i - SLIDE_PROPS.len()];
        entries[i] = Entry::read(spec);
        entries[i].access = Access::SetAndAdd(setter);
        i += 1;
    }
    entries[0].access = Access::SetAndAdd(Setter::Name);
    entries[2].access = Access::Add(Setter::Slide(2));
    entries[3].access = Access::SetAndAdd(Setter::Slide(3));
    entries[5].access = Access::Add(Setter::Slide(5));
    entries[6].access = Access::Add(Setter::Slide(6));
    compact(entries, [])
};
static SHAPE: Properties<SHAPE_WRITE_COUNT, 2> = {
    let mut entries = text_entries::<SHAPE_WRITE_COUNT>(
        SHAPE_PROPS,
        SHAPE_WRITABLE,
        super::spec::SHAPE_PLAIN.len(),
        super::text::SHAPE,
    );
    let mut i = 0;
    while i < entries.len() {
        let entry = &mut entries[i];
        if same_name(entry.spec.name, "zorder") {
            entry.access = Access::Set(Setter::ZIndex);
            entry.constraint = Constraint::Int {
                min: 0,
                max: u32::MAX as i64,
            };
        } else if same_name(entry.spec.name, "link") {
            entry.access = Access::Set(Setter::Link);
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
    entries[5].access = Access::Set(Setter::Label(0));
    entries[6].access = Access::Set(Setter::Label(1));
    entries[7].access = Access::Set(Setter::Placeholder);
    place_placement(&mut entries, SHAPE_PROPS.len());
    compact(
        entries,
        [
            Alias {
                name: "lineColor",
                entry: super::spec::SHAPE_BASE.len() + super::graphic::LINE_START,
            },
            Alias {
                name: "imageFill",
                entry: SHAPE_PROPS.len() - 2,
            },
        ],
    )
};
pub(super) const CROP_START: usize = FRAME_WRITE_COUNT + 2;
pub(super) const OUTLINE_START: usize = CROP_START + super::crop::KEYS.len();
pub(super) const PICTURE_PLACEMENT: usize = OUTLINE_START + super::graphic::OUTLINE.len();
const PICTURE_COUNT: usize = PICTURE_PLACEMENT + super::placement::KEYS.len() + 2;

// PowerPoint can omit presentation:class on chart frames. The same SVG
// labels belong to the frame whether addressed as a chart or an object.
static LABELS: [(Setter, PropSpec); 2] = [
    (Setter::Label(0), PropSpec::new("title", ValueType::Text)),
    (
        Setter::Label(1),
        PropSpec::new("description", ValueType::Text),
    ),
];
static EMBEDDED: Properties<{ FRAME_WRITE_COUNT + 2 }, 0> = {
    let mut entries = write_entries(FRAME_PROPS, GEOMETRY);
    let mut i = 0;
    while i < LABELS.len() {
        let entry = &mut entries[FRAME_WRITE_COUNT + i];
        *entry = Entry::read(LABELS[i].1);
        entry.access = Access::Set(LABELS[i].0);
        i += 1;
    }
    compact(entries, [])
};
pub(super) static EMBEDDED_PROPS: &[PropSpec] = &EMBEDDED.specs;

/// Fill in the turn and mirrors before the trailing write-only key.
const fn place_placement(entries: &mut [Entry<Setter>], start: usize) {
    let mut i = 0;
    while i < super::placement::KEYS.len() {
        let ty = if i == 0 {
            ValueType::Number
        } else {
            ValueType::Bool
        };
        let entry = &mut entries[start + i];
        *entry = Entry::read(PropSpec::new(super::placement::KEYS[i], ty));
        entry.access = Access::SetAndAdd(Setter::Placement(i as u8));
        if i == 0 {
            // The range PPTX can store.
            entry.constraint = Constraint::Number {
                min: i32::MIN as f64 / 60_000.0,
                max: i32::MAX as f64 / 60_000.0,
            };
        }
        i += 1;
    }
}
static PICTURE: Properties<PICTURE_COUNT, 5> = {
    let mut entries = write_entries::<PICTURE_COUNT>(FRAME_PROPS, GEOMETRY);
    entries[2].access = Access::Set(Setter::Alt);
    let mut i = 0;
    while i < FRAME_WRITE_COUNT {
        if let Access::Set(setter) = entries[i].access {
            entries[i].access = Access::SetAndAdd(setter);
        }
        i += 1;
    }
    let title = &mut entries[PICTURE_COUNT - 2];
    *title = Entry::read(LABELS[0].1);
    title.access = Access::Set(LABELS[0].0);
    let mut src = PropSpec::new("src", ValueType::Text);
    src.access.get = false;
    entries[PICTURE_COUNT - 1] = Entry::read(src);
    entries[PICTURE_COUNT - 1].access = Access::Add(Setter::Source);
    entries[FRAME_WRITE_COUNT] = Entry::read(PropSpec::new("link", ValueType::Text));
    entries[FRAME_WRITE_COUNT].access = Access::Set(Setter::Link);
    let opacity = &mut entries[FRAME_WRITE_COUNT + 1];
    *opacity = Entry::read(PropSpec::new("opacity", ValueType::Number));
    opacity.access = Access::Set(Setter::Graphic(
        litchi_odf_common::drawing::GraphicAttribute::ImageOpacity,
    ));
    opacity.constraint = Constraint::Number { min: 0., max: 1. };
    let mut i = 0;
    while i < super::crop::KEYS.len() {
        let mut edge = Entry::read(PropSpec::new(super::crop::KEYS[i], ValueType::Text));
        edge.access = Access::SetAndAdd(Setter::Crop(i as u8));
        entries[CROP_START + i] = edge;
        i += 1;
    }
    let mut i = 0;
    while i < super::graphic::OUTLINE.len() {
        let (attr, spec) = super::graphic::OUTLINE[i];
        let mut entry = Entry::read(spec);
        entry.access = Access::SetAndAdd(Setter::Graphic(attr));
        if matches!(spec.ty, ValueType::Number) {
            entry.constraint = Constraint::Number { min: 0., max: 1. };
        }
        entries[OUTLINE_START + i] = entry;
        i += 1;
    }
    place_placement(&mut entries, PICTURE_PLACEMENT);
    compact(
        entries,
        [
            Alias {
                name: "lineColor",
                entry: OUTLINE_START,
            },
            Alias {
                name: "crop.left",
                entry: CROP_START + 1,
            },
            Alias {
                name: "crop.top",
                entry: CROP_START + 2,
            },
            Alias {
                name: "crop.right",
                entry: CROP_START + 3,
            },
            Alias {
                name: "crop.bottom",
                entry: CROP_START + 4,
            },
        ],
    )
};
pub(super) static PICTURE_PROPS: &[PropSpec] = PICTURE.specs.split_at(PICTURE.specs.len() - 1).0;
pub(crate) const FRAME_WRITE_TABLE: crate::registry::Table<Setter, FRAME_WRITE_COUNT, 0> =
    crate::registry::Table::new(write_entries(FRAME_PROPS, GEOMETRY), []);
pub(crate) static GROUP_WRITE_TABLE: crate::registry::Table<Setter, GROUP_WRITE_COUNT, 0> = {
    let mut entries = write_entries::<GROUP_WRITE_COUNT>(GROUP_PROPS, &["name"]);
    entries[4].access = Access::Set(LABELS[0].0);
    entries[5].access = Access::Set(LABELS[1].0);
    entries[0].access = Access::SetAndAdd(Setter::Name);
    let i = GROUP_PROPS.len();
    entries[i] = Entry::read(PropSpec::new("shapes", ValueType::List));
    entries[i].spec.access.get = false;
    entries[i].access = Access::Add(Setter::Members);
    entries[i + 1] = Entry::read(PropSpec::new("ungroup", ValueType::Bool));
    entries[i + 1].spec.access.get = false;
    entries[i + 1].access = Access::Set(Setter::Ungroup);
    crate::registry::Table::new(entries, [])
};
const fn insertable<const N: usize>(mut entries: [Entry<Setter>; N]) -> Properties<N, 0> {
    let mut i = 0;
    while i < entries.len() {
        if let Access::Set(setter) = entries[i].access {
            entries[i].access = Access::SetAndAdd(setter);
        }
        i += 1;
    }
    compact(entries, [])
}

static PARAGRAPH: Properties<PARAGRAPH_WRITE_COUNT, 0> = insertable(text_entries(
    PARAGRAPH_PROPS,
    CHARACTER_KEYS,
    super::spec::PARAGRAPH_PLAIN.len(),
    super::text::PARAGRAPH,
));
static RUN: Properties<RUN_WRITE_COUNT, 0> = insertable(text_entries(
    RUN_PROPS,
    CHARACTER_KEYS,
    super::spec::RUN_PLAIN.len(),
    super::text::RUN,
));
static COMMENT: Properties<6, 0> = {
    let mut entries = write_entries::<6>(super::spec::COMMENT_PROPS, &["text", "x", "y"]);
    let mut i = 1;
    while i <= 3 {
        entries[i].access = Access::Set(Setter::Comment(i - 1));
        i += 1;
    }
    insertable(entries)
};
static NOTES: Properties<NOTES_WRITE_COUNT, 0> = insertable(text_entries(
    NOTES_PROPS,
    NOTES_WRITABLE,
    super::spec::NOTES_PLAIN.len(),
    super::text::NOTES,
));

pub(crate) static SLIDE_CAPABILITY_PROPS: &[PropSpec] = &SLIDE.specs;
// Shapes and placeholders share their read and set keys. Only the
// capability report needs a view without shape insertion permissions.
static PLACEHOLDER_CAPABILITY_PROPS: std::sync::LazyLock<Box<[PropSpec]>> =
    std::sync::LazyLock::new(|| {
        let mut props = SHAPE_CAPABILITY_PROPS.to_vec();
        for prop in &mut props {
            prop.access.add = false;
        }
        props.into_boxed_slice()
    });
pub(crate) static SHAPE_CAPABILITY_PROPS: &[PropSpec] = &SHAPE.specs;
pub(crate) const FRAME_CAPABILITY_PROPS: &[PropSpec] = &FRAME_WRITE_TABLE.readable();
pub(crate) static GROUP_CAPABILITY_PROPS: &[PropSpec] = &GROUP_WRITE_TABLE.readable();
pub(crate) static PARAGRAPH_CAPABILITY_PROPS: &[PropSpec] = &PARAGRAPH.specs;
pub(crate) static RUN_CAPABILITY_PROPS: &[PropSpec] = &RUN.specs;
pub(crate) const NOTES_CAPABILITY_PROPS: &[PropSpec] = &NOTES.specs;

const SIDE_START: usize = GROUP_PROPS.len() + super::connector::COLOR + super::graphic::PEN.len();
const CONNECTOR_COUNT: usize = SIDE_START + 3;

static CONNECTOR: Properties<CONNECTOR_COUNT, 1> = {
    use crate::value::LengthSpec;
    let mut entries = write_entries::<CONNECTOR_COUNT>(GROUP_PROPS, &["name"]);
    entries[4].access = Access::Set(LABELS[0].0);
    entries[5].access = Access::Set(LABELS[1].0);
    entries[3].access = Access::SetAndAdd(Setter::ZIndex);
    entries[3].constraint = Constraint::Int {
        min: 0,
        max: u32::MAX as i64,
    };
    entries[0].access = Access::SetAndAdd(Setter::Name);
    let extra = [
        ("startShape", ValueType::Text, None),
        ("endShape", ValueType::Text, None),
        ("startIdx", ValueType::Int, None),
        ("endIdx", ValueType::Int, None),
        (
            "shape",
            ValueType::Token(&super::connector::PRESETS),
            Some(Setter::Connector(4)),
        ),
        ("from", ValueType::Text, Some(Setter::Connector(0))),
        ("to", ValueType::Text, Some(Setter::Connector(1))),
        ("fromIdx", ValueType::Int, Some(Setter::Connector(2))),
        ("toIdx", ValueType::Int, Some(Setter::Connector(3))),
        (
            "x",
            ValueType::Length(LengthSpec::POSITION),
            Some(Setter::Connector(5)),
        ),
        (
            "y",
            ValueType::Length(LengthSpec::POSITION),
            Some(Setter::Connector(6)),
        ),
        (
            "width",
            ValueType::Length(LengthSpec::EXTENT),
            Some(Setter::Connector(7)),
        ),
        (
            "height",
            ValueType::Length(LengthSpec::EXTENT),
            Some(Setter::Connector(8)),
        ),
    ];
    let mut i = 0;
    while i < extra.len() {
        let (key, ty, setter) = extra[i];
        let entry = &mut entries[GROUP_PROPS.len() + i];
        *entry = Entry::read(PropSpec::new(key, ty));
        if let Some(setter) = setter {
            entry.access = Access::SetAndAdd(setter);
        }
        i += 1;
    }
    i = 0;
    while i < super::graphic::PEN.len() {
        let (attr, spec) = super::graphic::PEN[i];
        let mut entry = Entry::read(spec);
        entry.access = Access::SetAndAdd(Setter::Graphic(attr));
        if i == 0 {
            entry.spec.name = "color";
        }
        if matches!(spec.ty, ValueType::Number) {
            entry.constraint = Constraint::Number { min: 0., max: 1. };
        }
        entries[GROUP_PROPS.len() + super::connector::COLOR + i] = entry;
        i += 1;
    }
    i = 0;
    while i < 2 {
        let spec = PropSpec::new(
            ["fromSide", "toSide"][i],
            ValueType::Token(&super::connector::SIDES),
        );
        entries[SIDE_START + i] = Entry::read(spec);
        entries[SIDE_START + i].access = Access::SetAndAdd(Setter::Connector(9 + i as u8));
        i += 1;
    }
    entries[CONNECTOR_COUNT - 1].access = Access::SetAndAdd(Setter::Text);
    compact(
        entries,
        [Alias {
            name: "line.width",
            entry: GROUP_PROPS.len() + super::connector::COLOR + 1,
        }],
    )
};
pub(super) static CONNECTOR_PROPS: &[PropSpec] =
    CONNECTOR.specs.split_at(CONNECTOR.specs.len() - 1).0;

/// The capability property table of an element, by canonical name.
pub(crate) fn capability_props(name: &str) -> Option<&'static [PropSpec]> {
    Some(match name {
        "slide" => SLIDE_CAPABILITY_PROPS,
        "shape" => SHAPE_CAPABILITY_PROPS,
        "placeholder" => &PLACEHOLDER_CAPABILITY_PROPS,
        "picture" => &PICTURE.specs,
        "chart" | "ole" => EMBEDDED_PROPS,
        "media" => FRAME_CAPABILITY_PROPS,
        "table" => TABLE_PROPS,
        "group" => GROUP_CAPABILITY_PROPS,
        "connector" => &CONNECTOR.specs,
        "paragraph" => PARAGRAPH_CAPABILITY_PROPS,
        "run" => RUN_CAPABILITY_PROPS,
        "tc" => &CELL.specs,
        "notes" => NOTES_CAPABILITY_PROPS,
        "comment" => &COMMENT.specs,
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
    "comment",
    "hyperlink",
];

/// The canonical names of elements `add` creates.
pub(crate) const ADDABLE: &[&str] = &[
    "slide",
    "shape",
    "group",
    "connector",
    "picture",
    "paragraph",
    "run",
    "notes",
    "comment",
    "hyperlink",
    "linebreak",
];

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
pub(crate) static WRITE_GAPS: [GapSpec; 7] = [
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
        "ODP nested text formatting",
        "a character shortcut cannot address independent styles nested inside one run or a story without paragraphs",
    ),
    operation_gap(
        "set",
        "shape",
        "non-paragraph-story",
        "ODP rich text boxes",
        "Edit individual paragraphs or runs because replacing all the text can discard list structure and is refused when the text box contains drawings.",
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
        "Removing a drawing from notes or one referenced by ID is refused, but removing or renaming a drawing can leave links to its old name.",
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

//! Document properties visible at the root. Language and generator
//! remain available on the dedicated metadata node.

use super::{Node, OdtOwner};
use crate::Result;
use crate::node::spec::PropSpec;
use std::borrow::Cow;

use super::spec::{METADATA_PROPS, write};
use crate::node::Value;
use crate::value::{Length, LengthContext, LengthSpec, Tokens, ValueType};
use litchi_odt::page_layout::{Geometry, Property as P};

static ORIENTATION: Tokens = Tokens::new("orientation", &["portrait", "landscape"], &[]);
pub(super) static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);
pub(super) static NUMBERS: Tokens = Tokens::new(
    "page format",
    &[
        "decimal",
        "upperRoman",
        "lowerRoman",
        "upperLetter",
        "lowerLetter",
    ],
    &[],
);
const EXTENT: ValueType = ValueType::Length(LengthSpec::EXTENT);
pub(super) static PAGE_KEYS: [P; 14] = [
    P::Width,
    P::Height,
    P::Orientation,
    P::Top,
    P::Bottom,
    P::Left,
    P::Right,
    P::NumberFormat,
    P::WritingMode,
    P::Columns,
    P::Gap,
    P::Separator,
    P::Mirrored,
    P::Gutter,
];
static PAGE_FIELDS: [PropSpec; PAGE_KEYS.len()] = [
    write("pageWidth", EXTENT),
    write("pageHeight", EXTENT),
    write("orientation", ValueType::Token(&ORIENTATION)),
    write("marginTop", EXTENT),
    write("marginBottom", EXTENT),
    write("marginLeft", EXTENT),
    write("marginRight", EXTENT),
    write("pageNumFmt", ValueType::Token(&NUMBERS)),
    write("direction", ValueType::Token(&DIRECTION)),
    write("columns", ValueType::Int),
    write("columnSpace", EXTENT),
    write("columns.separator", ValueType::Bool),
    write("mirrorMargins", ValueType::Bool),
    write("marginGutter", EXTENT),
];

pub(super) static NUMBER_CODES: &[&str] = &["1", "I", "i", "A", "a"];
static MODES: &[&str] = &["lr-tb", "rl-tb"];

pub(super) fn odf_token(i: usize, token: &'static str) -> &'static str {
    let (tokens, codes) = match PAGE_KEYS[i] {
        P::WritingMode => (&DIRECTION, MODES),
        P::NumberFormat => (&NUMBERS, NUMBER_CODES),
        _ => return token,
    };
    tokens
        .values()
        .iter()
        .position(|&v| v == token)
        .map_or(token, |j| codes[j])
}

pub(super) fn valid_length(key: P, length: Length) -> bool {
    !matches!(key, P::Width | P::Height) || length.emu() > 0
}

pub(super) fn page_value(page: &Geometry<'_>, key: P) -> Option<Value<'static>> {
    let raw = page.get(key)?;
    let token = match key {
        P::Columns => {
            return raw
                .parse::<i64>()
                .ok()
                .filter(|n| (1..=45).contains(n))
                .map(Value::Int);
        },
        P::Gap | P::Separator
            if !matches!(page_value(page, P::Columns), Some(Value::Int(2..=45))) =>
        {
            return None;
        },
        P::Mirrored => {
            return match raw.as_ref() {
                "all" => Some(Value::Bool(false)),
                "mirrored" => Some(Value::Bool(true)),
                _ => None,
            };
        },
        P::Separator => return Some(Value::Bool(raw == "true")),
        P::NumberFormat => NUMBERS.values()[NUMBER_CODES.iter().position(|&v| v == raw)?],
        P::WritingMode => match raw.as_ref() {
            "lr-tb" | "lr" => "ltr",
            "rl-tb" | "rl" => "rtl",
            _ => return None,
        },
        P::Orientation => ORIENTATION.get(&raw)?,
        _ => {
            let length = Length::parse_in(&raw, LengthContext::Extent).ok()?;
            return valid_length(key, length).then_some(Value::Length(length));
        },
    };
    Some(Value::Token(token))
}

pub(super) struct Page {
    pub(super) values: [Option<Value<'static>>; PAGE_KEYS.len()],
    required: usize,
    omitted: bool,
}

// Keep one loop for the two document property tables. Specializing
// array::from_fn for each reader unrolls every Value construction.
#[inline(never)]
pub(super) fn project(
    slots: &mut [Option<Value<'static>>],
    read: &mut dyn FnMut(usize) -> Option<Value<'static>>,
) {
    for (i, slot) in slots.iter_mut().enumerate() {
        *slot = read(i);
    }
}

#[inline(never)]
pub(super) fn page_values(page: &Geometry<'_>) -> [Option<Value<'static>>; PAGE_KEYS.len()] {
    let mut values = [const { None }; PAGE_KEYS.len()];
    project(&mut values, &mut |i| page_value(page, PAGE_KEYS[i]));
    values
}

impl Page {
    fn read(page: Geometry<'_>) -> Self {
        let values = page_values(&page);
        let mut omitted =
            page.has_other_layouts() || page.has_explicit_columns() || page.has_region_geometry();
        for (&key, value) in PAGE_KEYS.iter().zip(&values) {
            if key == P::Separator || key == P::Gap && values[9] == Some(Value::Int(1)) {
                continue;
            }
            if value.is_none() && page.get(key).is_some() {
                omitted = true;
                break;
            }
        }
        let required = if page.uses_scoped_names() {
            0
        } else {
            P::Mirrored as usize
        };
        Self {
            values,
            required,
            omitted,
        }
    }
}

impl super::Odt {
    pub(super) fn page(&self) -> Result<Option<&Page>> {
        if let Some(projection) = self.0.page.get() {
            return Ok(projection.as_deref());
        }
        let geometry = self.page_geometry()?;
        Ok(self
            .0
            .page
            .get_or_init(|| geometry.map(|g| Box::new(Page::read(g))))
            .as_deref())
    }

    pub(super) fn page_geometry(&self) -> Result<Option<Geometry<'_>>> {
        match self.owner() {
            OdtOwner::Eager(doc) => Ok(doc.page_geometry()),
            #[cfg(any(unix, windows))]
            OdtOwner::Source(doc) => self.owner().finish(doc.page_geometry()),
        }
    }
}

/// Indices into the metadata projection in document property order.
pub(super) const INDICES: [usize; 9] = [0, 1, 2, 3, 4, 6, 7, 8, 10];

use super::write::defaults::FIELDS;
pub(super) const DEFAULT_START: usize = INDICES.len() + PAGE_FIELDS.len();
pub(super) static PAGE_PROPS: &[PropSpec] =
    PROPS.split_at(DEFAULT_START).0.split_at(INDICES.len()).1;
pub(super) static DEFAULT_PROPS: &[PropSpec] = PROPS.split_at(DEFAULT_START).1;

pub(super) static PROPS: &[PropSpec] = &{
    let mut props = [METADATA_PROPS[0]; DEFAULT_START + FIELDS.len()];
    let mut i = 0;
    while i < INDICES.len() {
        props[i] = METADATA_PROPS[INDICES[i]];
        i += 1;
    }
    while i < DEFAULT_START {
        props[i] = PAGE_FIELDS[i - INDICES.len()];
        i += 1;
    }
    while i < props.len() {
        props[i] = FIELDS[i - DEFAULT_START];
        i += 1;
    }
    props
};

impl Node<'_> {
    /// Project the two ranges independently. Core geometry and metadata
    /// reserve space before numbering, while scoped layouts and defaults
    /// can only use what remains after the required commands.
    pub(crate) fn document_dump_format(&self, optional: bool) -> Result<crate::node::Format<'_>> {
        use super::props::Props;
        use crate::node::{Format, Source};
        let count = self.odt.page()?.map_or(0, |page| page.required);
        let (core, settings) = PROPS.split_at(INDICES.len() + count);
        let (spec, source) = if optional {
            (settings, Props::Settings(self.odt, count))
        } else {
            (core, Props::of(self)?)
        };
        Ok(Format::new(spec, Source::Odt(source)))
    }

    /// Whether the dump has page geometry, optional settings or omissions.
    pub(crate) fn page_dump(&self) -> Result<(bool, bool, bool)> {
        let defaults = self.odt.default_values()?.is_some();
        if let Some(page) = self.odt.page()? {
            return Ok((
                page.values[..page.required].iter().any(Option::is_some),
                defaults || page.values[page.required..].iter().any(Option::is_some),
                page.omitted,
            ));
        }
        let skipped = match self.odt.owner() {
            OdtOwner::Eager(doc) => doc.has_page_layout(),
            #[cfg(any(unix, windows))]
            OdtOwner::Source(doc) => doc.has_page_layout(),
        };
        Ok((false, defaults, skipped))
    }

    pub(crate) fn document_language(&self) -> Result<Option<String>> {
        Ok(self.odt.metadata()?.and_then(|m| m.language))
    }

    /// Borrow the metadata already retained at open for dump planning.
    pub(crate) fn metadata_xml(&self) -> Result<Option<Cow<'_, [u8]>>> {
        let owner = self.odt.owner();
        owner.finish(match owner {
            OdtOwner::Eager(doc) => doc.member_bytes("meta.xml"),
            #[cfg(any(unix, windows))]
            OdtOwner::Source(doc) => doc
                .meta_xml()
                .map(|part| part.map(|xml| Cow::Borrowed(xml.as_bytes()))),
        })
    }
}

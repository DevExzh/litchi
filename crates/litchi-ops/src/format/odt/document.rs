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
static DIRECTION: Tokens = Tokens::new("direction", &["ltr", "rtl"], &[]);
static NUMBERS: Tokens = Tokens::new(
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
pub(super) static PAGE_KEYS: [P; 12] = [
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
];
pub(super) static PAGE_PROPS: [PropSpec; 12] = [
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
];

static NUMBER_CODES: &[&str] = &["1", "I", "i", "A", "a"];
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

impl super::Odt {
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

pub(super) static PROPS: &[PropSpec] = &{
    let mut props = [METADATA_PROPS[0]; INDICES.len() + PAGE_PROPS.len()];
    let mut i = 0;
    while i < INDICES.len() {
        props[i] = METADATA_PROPS[INDICES[i]];
        i += 1;
    }
    while i < props.len() {
        props[i] = PAGE_PROPS[i - INDICES.len()];
        i += 1;
    }
    props
};

impl Node<'_> {
    /// Whether there is a page assignment to replay and whether the
    /// document uses additional layouts or unrepresentable values.
    pub(crate) fn page_dump(&self) -> Result<(bool, bool)> {
        let Some(page) = self.odt.page_geometry()? else {
            return Ok((false, false));
        };
        let mut writable = false;
        let mut omitted = page.has_other_layouts() || page.has_explicit_columns();
        for &key in &PAGE_KEYS {
            if key == P::Gap && page_value(&page, P::Columns) == Some(Value::Int(1)) {
                continue;
            }
            if page_value(&page, key).is_some() {
                writable = true;
            } else if key != P::Separator && page.get(key).is_some() {
                omitted = true;
            }
        }
        Ok((writable, omitted))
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

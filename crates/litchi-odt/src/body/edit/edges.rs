//! Paragraph sides use the same ODF lengths and border declarations as cells.

use super::table::{LINE_WIDTHS, PADDING, SIDES, TableProperty, invalid};
use super::{Ns, ParagraphPropertyUpdate, Prefixes, Result, rewrite_tag, xml};
use crate::body::properties::Field;

// A local shorthand replaces inherited values, but individual sides in
// this same declaration win independently of XML attribute order.
pub(in crate::body) fn overlay<'a>(
    fields: &mut Vec<(TableProperty, Field<'a>)>,
    explicit: &mut u8,
    declared: &mut u8,
    conflicting: &mut u8,
    key: &[u8],
    value: Field<'a>,
) {
    for (i, side) in SIDES.iter().chain(&PADDING).enumerate() {
        let name = side.attribute().2;
        let direct = key == name.as_bytes();
        let short = if i < 4 {
            b"border".as_slice()
        } else {
            b"padding"
        };
        if !direct && key != short {
            continue;
        }
        let bit = 1 << i;
        if *declared & bit == 0 {
            *conflicting &= !bit;
        }
        if let Some((_, held)) = fields.iter_mut().find(|(k, _)| k == side) {
            if *declared & bit != 0 && *held != value {
                *conflicting |= bit;
            }
            if direct || *explicit & bit == 0 {
                *held = value.clone();
            }
        } else {
            fields.push((*side, value.clone()));
        }
        *declared |= bit;
        if direct {
            *explicit |= bit;
        }
    }
}

impl crate::body::ParagraphProperties<'_> {
    /// A shorthand and a side declare different values in the same style.
    #[must_use]
    pub fn conflicting_edge(&self, side: TableProperty) -> bool {
        SIDES
            .iter()
            .chain(&PADDING)
            .position(|k| *k == side)
            .is_some_and(|i| self.conflicting_edges & (1 << i) != 0)
    }
}

impl ParagraphPropertyUpdate {
    /// Set one physical border or padding side using an ODF value.
    ///
    /// # Errors
    ///
    /// Returns an error for other properties or malformed values.
    pub fn set_edge(&mut self, side: TableProperty, value: String) -> Result<()> {
        if PADDING.contains(&side) {
            let length = litchi_odf_common::value::parse_length(&value)
                .map_err(|_| invalid("invalid paragraph padding"))?;
            crate::body::properties::check_length(length, "paragraph padding", false)?;
        } else if !SIDES.contains(&side) || !side.accepts(&value) {
            return Err(invalid("invalid paragraph border or padding"));
        }
        self.put_edge(side, value);
        Ok(())
    }

    pub(in crate::body) fn put_edge(&mut self, side: TableProperty, value: String) {
        self.edges.retain(|(k, _)| *k != side);
        self.edges.push((side, value));
    }
}

// Writer may prefer the shorthand over a side. Expand only the affected
// shorthands and drop stale double-line widths on the edited sides.
pub(super) fn rewrite(
    tag: &str,
    prefixes: &Prefixes,
    mut changes: Vec<(Ns, &'static str, Option<String>)>,
) -> String {
    let read = |ns, key| {
        xml::attributes(tag)
            .find(|(name, _)| prefixes.is(name.as_bytes(), ns, key))
            .map(|(_, raw)| xml::unescape(raw))
    };
    let mut touched = 0;
    for (_, name, _) in &changes {
        if let Some(i) = SIDES
            .iter()
            .chain(&PADDING)
            .position(|side| side.attribute().2 == *name)
        {
            touched |= 1u8 << i;
        }
    }
    let mut expand = |ns, short, mask: u8| {
        if mask == 0 {
            return;
        }
        let common = read(ns, short);
        if common.is_some() {
            changes.push((ns, short, None));
        }
        for i in 0..4 {
            let name = match short {
                "border" => SIDES[i].attribute().2,
                "padding" => PADDING[i].attribute().2,
                _ => LINE_WIDTHS[i],
            };
            if mask & (1 << i) != 0 {
                if ns == Ns::Style {
                    changes.push((ns, name, None));
                }
            } else if let Some(value) = &common
                && read(ns, name).is_none()
            {
                changes.push((ns, name, Some(value.to_string())));
            }
        }
    };
    expand(Ns::Fo, "border", touched & 15);
    expand(Ns::Fo, "padding", touched >> 4);
    expand(Ns::Style, "border-line-width", touched & 15);
    rewrite_tag(tag, prefixes, &changes)
}

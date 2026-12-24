//! Complete field destinations, with inert instruction and cached result.

use super::super::{Group, check_text, escape};
use super::{Error, Expected, InlineObject, Package, Source, Splices, refused};
use std::collections::HashSet;

impl InlineObject {
    /// Encode the supplied instruction and cached result without evaluation.
    ///
    /// # Errors
    /// Refuses empty instructions and invalid control characters.
    pub fn field(code: &str, text: String) -> Result<Self, Error> {
        Self::encode_field(code, text, "")
    }

    fn encode_field(code: &str, text: String, format: &str) -> Result<Self, Error> {
        check_text(code, "instruction")?;
        if code.trim().is_empty() {
            return Err(refused());
        }
        let mut bytes = br"{\field{\*\fldinst \uc1 ".to_vec();
        bytes.extend_from_slice(escape(code).as_bytes());
        bytes.extend_from_slice(br"}{\fldrslt ");
        bytes.extend_from_slice(format.as_bytes());
        crate::edit::destination_splice::encode_text(&text, false, &mut bytes)?;
        bytes.extend_from_slice(b"}}");
        Ok(Self::new(bytes, Expected::Field(code.to_owned(), text)))
    }
}

/// The group of every parsed field, in the order of the model.
pub(super) fn groups<'a>(
    source: &'a Source<'_>,
    package: &Package,
) -> Result<Vec<&'a Group>, Error> {
    // The parser records fields at their closing brace. It reads a field in
    // another field's instruction as a part of that instruction, and one in a
    // text box or an embedded object as a part of that.
    let mut groups = Vec::new();
    let mut skipped = 0;
    for (i, group) in source.groups.iter().enumerate() {
        if group.open < skipped {
            continue;
        }
        match group.word.as_slice() {
            b"field" => groups.push((group.close, i)),
            b"fldinst" | b"shptxt" | b"dptxbxtext" | b"object" => skipped = group.close,
            _ => {},
        }
    }
    groups.sort_unstable();
    if groups.len() != package.fields().len() {
        return Err(refused());
    }
    Ok(groups
        .into_iter()
        .filter_map(|(_, i)| source.groups.get(i))
        .collect())
}

/// Stage the removal of the fields at `indices` and return the indices of
/// every field that goes, nested ones included.
pub(super) fn remove(
    source: &Source<'_>,
    package: &Package,
    indices: &[usize],
    edits: &mut Splices,
) -> Result<Vec<usize>, Error> {
    let groups = groups(source, package)?;
    let mut removed = Vec::new();
    for &i in indices {
        if package
            .fields()
            .get(i)
            .is_none_or(|f| f.owner != crate::FieldOwner::Body)
        {
            return Err(Error::unsupported_source(
                "RTF field removal requires a field of the body",
            ));
        }
        let group = *groups.get(i).ok_or_else(refused)?;
        // Nested fields close before the field that holds them.
        let nested = groups
            .get(..i)
            .unwrap_or_default()
            .iter()
            .rev()
            .take_while(|g| g.open > group.open)
            .count();
        removed.extend(i - nested..=i);
        edits.push((group.range.clone(), crossing(source, group)));
    }
    removed.sort_unstable();
    Ok(removed)
}

/// The start and end markers in `field` whose counterpart lies outside it.
/// They belong to a bookmark or a comment that outlives the field.
fn crossing(source: &Source<'_>, field: &Group) -> Vec<u8> {
    let first = source.groups.partition_point(|g| g.open <= field.open);
    let groups = source.groups.get(first..).unwrap_or_default();
    let inside = groups.partition_point(|g| g.open < field.close);
    let groups = groups.get(..inside).unwrap_or_default();
    // Whether a marker starts a range, and the name of the range.
    let marker = |group: &Group| {
        let (start, kind) = match group.word.as_slice() {
            b"bkmkstart" => (true, 'b'),
            b"bkmkend" => (false, 'b'),
            b"atrfstart" => (true, 'c'),
            b"atrfend" => (false, 'c'),
            _ => return None,
        };
        let mut name = source.group_text(group);
        name.push(kind);
        Some((start, name))
    };
    let mut open = HashSet::new();
    let mut kept = Vec::new();
    for (i, group) in groups.iter().enumerate() {
        if let Some((start, name)) = marker(group)
            && !(if start {
                open.insert(name)
            } else {
                open.remove(&name)
            })
        {
            kept.push(i);
        }
    }
    // The last start of each name still open is the one without an end.
    for (i, group) in groups.iter().enumerate().rev() {
        if let Some((true, name)) = marker(group)
            && open.remove(&name)
        {
            kept.push(i);
        }
    }
    kept.sort_unstable();
    let mut bytes = Vec::new();
    for group in kept.iter().filter_map(|&i| groups.get(i)) {
        let raw = source.bytes().get(group.range.clone());
        bytes.extend_from_slice(raw.unwrap_or_default());
    }
    bytes
}

pub(super) fn verify_removal(old: &Package, new: &Package, removed: &[usize]) -> Result<(), Error> {
    let mut fields = new.fields().iter();
    for (i, f) in old.fields().iter().enumerate() {
        if removed.binary_search(&i).is_ok() {
            continue;
        }
        if fields.next().is_none_or(|g| {
            f.position != g.position
                || f.owner != g.owner
                || f.instruction != g.instruction
                || f.result != g.result
        }) {
            return Err(refused());
        }
    }
    if fields.next().is_some() {
        return Err(refused());
    }
    Ok(())
}

impl InlineObject {
    /// Create an external or bookmark hyperlink with a stored display result.
    ///
    /// # Errors
    /// Refuses invalid control characters and operands that cannot be represented.
    pub fn hyperlink(
        url: Option<&str>,
        anchor: Option<&str>,
        tooltip: Option<&str>,
        text: &str,
    ) -> Result<Self, Error> {
        use crate::field::quoted_field_operand as quote;
        let mut code = String::from("HYPERLINK");
        for (prefix, value) in [(" ", url), (r" \l ", anchor), (r" \o ", tooltip)] {
            if let Some(value) = value {
                code = format!("{code}{prefix}{}", quote(value));
            }
        }
        let field = crate::Field::parse_instruction(&code);
        let link = field.hyperlink().ok_or_else(refused)?;
        if link.external_target() != url
            || link.bookmark() != anchor
            || link.screen_tip() != tooltip
        {
            return Err(refused());
        }
        // Word underlines a link. The color it adds needs an entry in the
        // color table of the document.
        Self::encode_field(
            &code,
            text.to_owned(),
            if text.is_empty() { "" } else { r"\ul " },
        )
    }
}

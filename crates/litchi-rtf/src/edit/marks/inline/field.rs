//! Complete field destinations, with inert instruction and cached result.

use super::super::{Group, check_text, escape};
use super::{
    Bump, Error, Expected, InlineObject, Package, Source, Splices, UNSAFE, anchors, run_transport,
};
use std::collections::HashMap;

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
            return Err(UNSAFE);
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

/// The markers of ranges that can cross the edge of a field.
const RANGES: [[&[u8]; 2]; 2] = [[b"bkmkstart", b"bkmkend"], [b"atrfstart", b"atrfend"]];

/// The group of every parsed field, in the order of the model.
fn groups<'a>(source: &'a Source<'_>, package: &Package) -> Result<Vec<&'a Group>, Error> {
    // The parser records fields at their closing brace. It reads a field in
    // another field's instruction as a part of that instruction.
    let mut groups = Vec::new();
    let mut instruction = 0;
    for (i, group) in source.groups.iter().enumerate() {
        if group.open < instruction {
            continue;
        }
        match group.word.as_slice() {
            b"field" => groups.push((group.close, i)),
            b"fldinst" => instruction = group.close,
            _ => {},
        }
    }
    groups.sort_unstable();
    if groups.len() != package.fields().len() {
        return Err(UNSAFE);
    }
    Ok(groups
        .into_iter()
        .filter_map(|(_, i)| source.groups.get(i))
        .collect())
}

/// For every body paragraph, the number of fields of the body and its table
/// cells that end before its first character and before its terminator.
///
/// # Errors
/// Refuses sources whose fields or paragraphs cannot be located.
pub fn main_story_field_counts(package: &Package) -> Result<Vec<[usize; 2]>, Error> {
    let bytes = package.source_bytes().ok_or(UNSAFE)?;
    let view = run_transport(bytes)?;
    let input = view
        .as_deref()
        .or_else(|| std::str::from_utf8(bytes).ok())
        .ok_or(UNSAFE)?;
    let arena = Bump::new();
    let source = Source::new(package, input, &arena)?;
    let groups = groups(&source, package)?;
    let mut ends = package
        .fields()
        .iter()
        .zip(groups)
        .filter(|(field, _)| {
            matches!(
                field.owner,
                crate::FieldOwner::Body | crate::FieldOwner::TableCell(_)
            )
        })
        .map(|(_, group)| group.range.end)
        .peekable();
    let mut count = 0;
    let anchors = anchors(&source, package)?;
    Ok(anchors
        .into_iter()
        .map(|range| {
            [range.start, range.end].map(|at| {
                while ends.next_if(|end| *end <= at).is_some() {
                    count += 1;
                }
                count
            })
        })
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
        let group = *groups.get(i).ok_or(UNSAFE)?;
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
    let mut open: HashMap<String, usize> = HashMap::new();
    let mut kept = Vec::new();
    for (i, group) in source.groups.iter().enumerate().skip(first) {
        if group.open > field.close {
            break;
        }
        let word = group.word.as_slice();
        let Some(pair) = RANGES.iter().position(|pair| pair.contains(&word)) else {
            continue;
        };
        let mut name = source.group_text(group);
        name.push(if pair == 0 { 'b' } else { 'c' });
        if RANGES.iter().any(|[start, _]| *start == word) {
            kept.extend(open.insert(name, i));
        } else if open.remove(&name).is_none() {
            kept.push(i);
        }
    }
    kept.extend(open.into_values());
    kept.sort_unstable();
    kept.iter()
        .filter_map(|&i| source.bytes().get(source.groups.get(i)?.range.clone()))
        .collect::<Vec<_>>()
        .concat()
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
            return Err(UNSAFE);
        }
    }
    if fields.next().is_some() {
        return Err(UNSAFE);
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
            if let Some(s) = value {
                code.push_str(prefix);
                code.push_str(&quote(s));
            }
        }
        let field = crate::Field::parse_instruction(&code);
        let link = field.hyperlink().ok_or(UNSAFE)?;
        if link.external_target() != url
            || link.bookmark() != anchor
            || link.screen_tip() != tooltip
        {
            return Err(UNSAFE);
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

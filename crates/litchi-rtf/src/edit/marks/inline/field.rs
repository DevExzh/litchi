//! Complete field destinations, with inert instruction and cached result.

use super::super::{check_text, escape};
use super::{Error, Expected, InlineObject, Package, Source, Splices, UNSAFE};

impl InlineObject {
    /// Encode the supplied instruction and cached result without evaluation.
    ///
    /// # Errors
    /// Refuses empty instructions and invalid control characters.
    pub fn field(code: String, text: String) -> Result<Self, Error> {
        check_text(&code, "instruction")?;
        if code.trim().is_empty() {
            return Err(UNSAFE);
        }
        let mut bytes = br"{\field{\*\fldinst \uc1 ".to_vec();
        bytes.extend_from_slice(escape(&code).as_bytes());
        bytes.extend_from_slice(br"}{\fldrslt ");
        crate::edit::destination_splice::encode_text(&text, false, &mut bytes)?;
        bytes.extend_from_slice(b"}}");
        Ok(Self {
            bytes,
            expected: Expected::Field(code, text),
        })
    }
}

pub(super) fn remove(
    source: &Source<'_>,
    package: &Package,
    indices: &[usize],
    edits: &mut Splices,
) -> Result<(), Error> {
    // The parser records fields at their closing brace, including nested
    // result fields. Require a one-to-one mapping before taking any range.
    let mut groups: Vec<_> = source.groups_named(b"field").collect();
    groups.sort_unstable_by_key(|g| g.close);
    if groups.len() != package.fields().len() {
        return Err(UNSAFE);
    }
    for &i in indices {
        if package
            .fields()
            .get(i)
            .is_none_or(|f| f.owner != crate::FieldOwner::Body || f.status.locked)
        {
            return Err(Error::unsupported_source(
                "RTF field removal requires an unlocked body field",
            ));
        }
        edits.push((groups.get(i).ok_or(UNSAFE)?.range.clone(), Vec::new()));
    }
    Ok(())
}

pub(super) fn verify_removal(old: &Package, new: &Package, indices: &[usize]) -> Result<(), Error> {
    let mut fields = new.fields().iter();
    for (i, f) in old.fields().iter().enumerate() {
        if indices.binary_search(&i).is_ok() {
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
        Self::field(code, text.to_owned())
    }
}

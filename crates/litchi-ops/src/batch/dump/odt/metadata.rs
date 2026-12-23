//! ODT document properties are a single final edit. Putting them before
//! the body would charge their bytes to every replay snapshot.

use super::super::{Code, Command, ElementKind, Error, FileFormat, Node, Out, PropValue, Result};
use crate::transaction::SemanticLimits;

pub(in crate::batch::dump) fn document_properties(out: &mut Out, root: &Node<'_>) -> Result<()> {
    let Some(odt) = root.as_odt() else {
        return Ok(());
    };
    let Some(xml) = odt.metadata_xml()? else {
        return Ok(());
    };
    // Skip producers' generator-only parts without parsing them. Local
    // names also cover default namespaces and nonstandard prefixes.
    let has = |name: &str| memchr::memmem::find(&xml, name.as_bytes()).is_some();
    let mut omitted = has("editing-cycles") || has("creation-date") || has("date>");
    if ["title", "subject", "description", "creator", "keyword"]
        .iter()
        .any(|key| has(key))
    {
        // One value is limited to 1 MiB. Keep the entire source part
        // within that bound, including repeated keywords and XML syntax.
        if xml.len() > 1024 * 1024 || !fits_history(out) {
            omitted = true;
        } else {
            let mut props = out.props(root, ElementKind::Document, Command::Set, &[])?;
            if matches!(props.get(crate::keys::KEYWORDS), Some(PropValue::List(words)) if words.iter().any(String::is_empty))
            {
                omitted = true;
                props = props
                    .into_iter()
                    .filter(|(key, _)| key.as_str() != "keywords")
                    .collect();
            }
            omitted |= props.is_empty();
            out.set("/", props);
        }
    }
    if omitted {
        out.warnings.push(
            Error::new(
                Code::UnsupportedProperty,
                "dump skipped read-only, unreadable or oversized ODT document properties",
            )
            .with_property_wire("metadata")
            .with_format(FileFormat::Odt),
        );
    }
    Ok(())
}

/// Reserve room for an extra package snapshot without replaying the
/// body. Count each item as a separate edit, with room for generated XML,
/// escaped property values and the blank package.
fn fits_history(out: &Out) -> bool {
    let limits = SemanticLimits::default();
    let count = out.items.len();
    if count >= limits.max_operations() {
        return false;
    }
    let mut bytes = count * 4096;
    for item in &out.items {
        if let Some(props) = &item.props {
            for (_, value) in props.iter() {
                if let PropValue::Text(text) = value {
                    bytes = bytes.saturating_add(text.len().saturating_mul(6));
                }
            }
        }
    }
    bytes.saturating_mul(count) < limits.max_snapshot_bytes() / 2
}

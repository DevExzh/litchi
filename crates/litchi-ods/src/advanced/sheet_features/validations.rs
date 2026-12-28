//! Validate the workbook-wide rule names before changing any bindings.
use super::{
    OFFICE, Result, Span, TABLE, attributes::field, children, descendants_of, invalid,
    invalid_error,
};
use std::collections::BTreeMap;

pub(super) fn definitions(
    xml: &str,
    spans: &[Span],
) -> Result<(Option<usize>, BTreeMap<String, usize>)> {
    let containers = descendants_of(spans, OFFICE, "spreadsheet", TABLE, "content-validations");
    if containers.len() > 1 {
        return invalid("ambiguous ODS content-validations containers");
    }
    let container = containers.first().copied();
    let mut entries = BTreeMap::new();
    if let Some(parent) = container {
        for i in children(spans, parent, TABLE, "content-validation") {
            let name = field(xml, spans, i, "table:name")?
                .filter(|name| !name.trim().is_empty())
                .ok_or_else(|| invalid_error("ODS content-validation has no table:name"))?;
            if entries.contains_key(&name) {
                return invalid(format!("duplicate ODS validation rule '{name}'"));
            }
            entries.insert(name, i);
        }
    }
    // Even an unbound definition reserves its name. A dangling reference
    // on another sheet must not silently acquire the rule being added.
    if xml.contains("content-validation-name") {
        for (i, span) in spans.iter().enumerate() {
            if span.namespace.as_deref() == Some(TABLE)
                && matches!(span.local.as_str(), "table-cell" | "covered-table-cell")
                && let Some(name) = field(xml, spans, i, "table:content-validation-name")?
                && !entries.contains_key(&name)
            {
                return invalid(format!("missing ODS validation rule '{name}'"));
            }
        }
    }
    Ok((container, entries))
}

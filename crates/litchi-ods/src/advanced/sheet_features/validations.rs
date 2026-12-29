//! Resolve rule names across the workbook without repairing unrelated bindings.
use super::{
    OFFICE, Result, Span, TABLE, attributes::field, children, descendants_of, invalid,
    invalid_error, is_self_closing_span,
};
use std::collections::BTreeSet;

fn containers(spans: &[Span]) -> Vec<usize> {
    descendants_of(spans, OFFICE, "spreadsheet", TABLE, "content-validations")
}

/// Append after the existing definitions so the returned catalog index
/// still identifies the new rule when a producer wrote multiple blocks.
pub(super) fn next_rule(xml: &str, spans: &[Span]) -> Result<(Option<usize>, String)> {
    let mut parent = None;
    let mut names = BTreeSet::new();
    let mut number = 1usize;
    for block in containers(spans) {
        if parent.is_none() || !is_self_closing_span(xml, &spans[block])? {
            parent = Some(block);
        }
        for i in super::drawing::direct(spans, block, TABLE, "content-validation") {
            if let Some(name) = field(xml, spans, i, "table:name")? {
                number += 1;
                names.insert(name);
            }
        }
    }
    // A dangling binding must not silently acquire the new rule.
    if xml.contains("content-validation-name") {
        for (i, span) in spans.iter().enumerate() {
            if span.namespace.as_deref() == Some(TABLE)
                && matches!(span.local.as_str(), "table-cell" | "covered-table-cell")
                && let Some(name) = field(xml, spans, i, "table:content-validation-name")?
            {
                names.insert(name);
            }
        }
    }
    loop {
        let name = format!("val{number}");
        if !names.contains(&name) {
            return Ok((parent, name));
        }
        number += 1;
    }
}

/// Only the edited rule needs an unambiguous definition.
pub(super) fn definition(xml: &str, spans: &[Span], name: &str) -> Result<usize> {
    let mut found = None;
    for block in containers(spans) {
        for i in super::drawing::direct(spans, block, TABLE, "content-validation") {
            if field(xml, spans, i, "table:name")?.as_deref() == Some(name)
                && found.replace(i).is_some()
            {
                return invalid(format!("duplicate ODS validation rule '{name}'"));
            }
        }
    }
    found.ok_or_else(|| invalid_error("ODS validation definition is missing"))
}

/// A producer may keep extensions on the rule or rich markup in its
/// messages. Update the attributes in place and replace only a message
/// that actually changed.
pub(super) fn replacement(
    xml: &str,
    spans: &[Span],
    i: usize,
    sheet: &str,
    held: &super::Validation,
    spec: &super::ValidationSpec,
) -> Result<Vec<super::Splice>> {
    use super::attributes;
    use litchi_odf_common::namespace::OFNS;
    let span = &spans[i];
    let original = &xml[span.start..span.tag_end];
    let mut tag = original.to_owned();
    let mut scope = attributes::scope(xml, spans, i)?;
    if spec.condition != held.condition {
        let value = (!spec.condition.is_empty()).then_some(spec.condition.as_str());
        tag = scope.set(&tag, TABLE, "table:condition", value)?;
    }
    if spec.condition.starts_with("of:")
        && scope.prefix(OFNS) != Some("of")
        && !super::root_namespace_declared(&tag, "of")
    {
        tag = super::bind_local(tag, "of", OFNS);
    }
    if spec.allow_empty != held.allow_empty {
        let value = if spec.allow_empty { "true" } else { "false" };
        tag = scope.set(&tag, TABLE, "table:allow-empty-cell", Some(value))?;
    }
    if spec.display_list != held.display_list {
        let value = if spec.display_list {
            "unsorted"
        } else {
            "none"
        };
        tag = scope.set(&tag, TABLE, "table:display-list", Some(value))?;
    }
    if (spec.ranges != held.ranges || spec.condition != held.condition)
        && let Some(r) = spec.ranges.first()
    {
        let base = super::address(sheet, (r.0, r.1, r.0, r.1));
        tag = scope.set(&tag, TABLE, "table:base-cell-address", Some(&base))?;
    }
    let help = held.help.as_ref().unwrap_or(&(None, None, false)) != &spec.help;
    let error = match &held.error {
        Some(current) => current != &spec.error,
        None => {
            spec.error.0 != "stop"
                || spec.error.1.is_some()
                || spec.error.2.is_some()
                || spec.error.3
        },
    };
    // Reuse the original spelling whenever the authored fragment accepts
    // it. Producers can separate attributes with extra spaces or newlines.
    if tag != original || (tag.ends_with("/>") && (help || error)) {
        let compact = if tag.ends_with("/>") {
            super::AuthoredXmlFragment::markup(tag.as_bytes())
        } else {
            super::AuthoredXmlFragment::start_tag(tag.as_bytes())
        };
        if compact.is_err() {
            let (name, attrs, empty) = super::tag_parts(&tag)?;
            tag = super::render_tag(&name, &attrs, empty);
        }
    }
    let mut edits = Vec::new();
    if help || error {
        let (new_help, new_error) = super::messages(spec);
        let mut add = String::new();
        for (local, change, new) in [
            ("help-message", help, new_help),
            ("error-message", error, new_error),
        ] {
            if !change {
                continue;
            }
            let markup = attributes::validation(xml, spans, i, new)?;
            match children(spans, i, TABLE, local).as_slice() {
                [child] => {
                    let s = &spans[*child];
                    edits.push((s.start..s.end, markup.into_bytes()));
                },
                [] => add.push_str(&markup),
                _ => {
                    return invalid(format!(
                        "ambiguous {local} in ODS validation '{}'",
                        held.name
                    ));
                },
            }
        }
        if !add.is_empty() {
            if tag.ends_with("/>") {
                tag.replace_range(tag.len() - 2.., ">");
                tag.push_str(&add);
                tag.push_str(&format!("</{}>", crate::advanced::start_qname(xml, span)?));
            } else {
                let at = if help && children(spans, i, TABLE, "help-message").is_empty() {
                    span.tag_end
                } else {
                    span.close_start
                };
                edits.push((at..at, add.into_bytes()));
            }
        }
    }
    edits.push((span.start..span.tag_end, tag.into_bytes()));
    Ok(edits)
}

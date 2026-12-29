//! Namespace bindings at a grid edit, including declarations on the target.
use super::{Result, STYLE, Span, TABLE};
use litchi_odf_common::drawing::style::AttributeScope;

pub(super) fn scope(xml: &str, spans: &[Span], index: usize) -> Result<AttributeScope> {
    let ancestors: Vec<_> = std::iter::successors(Some(index), |&i| spans[i].parent).collect();
    let mut scope = AttributeScope::default();
    for i in ancestors.into_iter().rev() {
        let span = &spans[i];
        scope.include(&xml[span.start..span.tag_end])?;
    }
    Ok(scope)
}

pub(super) fn field(xml: &str, spans: &[Span], i: usize, key: &str) -> Result<Option<String>> {
    let span = &spans[i];
    let tag = &xml[span.start..span.tag_end];
    let (prefix, local) = key
        .split_once(':')
        .ok_or_else(|| super::invalid_error("expected a qualified attribute"))?;
    let ns = if prefix == "table" { TABLE } else { STYLE };
    if !tag.contains(local) {
        return Ok(None);
    }
    // An attribute with the element's own prefix shares its resolved namespace.
    if span.namespace.as_deref() == Some(ns)
        && tag[1..]
            .strip_prefix(prefix)
            .is_some_and(|s| s.starts_with(':'))
        && let Some(n) = super::attribute(xml, span, key.as_bytes())?
    {
        return Ok(Some(n));
    }
    crate::advanced::resolved_attribute(xml, spans, i, ns, local)
}

// Only for newly authored grid tags with double-quoted attributes. Leave
// values (such as a user-defined style name containing "table:") alone.
pub(super) fn grid_markup(scope: &AttributeScope, markup: String) -> String {
    let Some(prefix) = scope.prefix(TABLE).filter(|p| *p != "table") else {
        return markup;
    };
    let mut out = String::new();
    let prefix = format!("{prefix}:");
    for (i, part) in markup.split('"').enumerate() {
        if i != 0 {
            out.push('"');
        }
        if i % 2 == 0 {
            out.push_str(&part.replace("table:", &prefix));
        } else {
            out.push_str(part);
        }
    }
    out
}

// A newly written rule uses canonical table and text names. Its parent
// can shadow either declaration, even when the root uses both normally.
pub(super) fn validation(
    xml: &str,
    spans: &[Span],
    parent: usize,
    mut markup: String,
) -> Result<String> {
    use litchi_odf_common::namespace::OFNS;
    let bindings = scope(xml, spans, parent)?;
    // The condition's value uses a qualified formula prefix too. Calc
    // discards the condition on save if the prefix is missing or shadowed.
    if markup.contains(r#" table:condition="of:"#) && bindings.prefix(OFNS) != Some("of") {
        markup = super::bind_local(markup, "of", OFNS);
    }
    for (prefix, uri) in [("table", TABLE), ("text", super::TEXT)] {
        if bindings.prefix(uri) != Some(prefix) {
            markup = super::bind_local(markup, prefix, uri);
        }
    }
    Ok(markup)
}

/// The page-break writer copies properties to a sibling style. Declarations
/// on the properties themselves travel with the tag, those on the old style
/// are only in scope there. Carry just the bindings used by copied attributes.
pub(super) fn bind_break_properties(
    xml: &str,
    spans: &[Span],
    container: usize,
    family: &str,
    styles: &mut std::collections::BTreeMap<String, String>,
) -> Result<()> {
    for i in super::drawing::direct(spans, container, STYLE, "style") {
        let head = &xml[spans[i].start..spans[i].tag_end];
        if !head.contains("xmlns:")
            || field(xml, spans, i, "style:family")?.as_deref() != Some(family)
        {
            continue;
        }
        let Some(tag) = field(xml, spans, i, "style:name")?
            .and_then(|name| styles.get_mut(&name))
            .filter(|tag| !tag.is_empty())
        else {
            continue;
        };
        let attrs = super::tag_parts(tag)?.1;
        for (key, uri) in super::tag_parts(head)?.1 {
            if let Some(prefix) = key.strip_prefix("xmlns:")
                && !attrs.iter().any(|(name, _)| name == &key)
                // The break is authored separately. Its declaration alone
                // must not turn removal into a nonempty derived style.
                && attrs.iter().any(|(name, _)| {
                    name != "fo:break-before" && name.split_once(':').is_some_and(|(p, _)| p == prefix)
                })
            {
                *tag = super::bind_local(std::mem::take(tag), prefix, &super::escape_xml(&uri));
            }
        }
    }
    Ok(())
}

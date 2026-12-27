//! Equal columns and the optional rule between them.

use super::{Geometry, Ns, P, Result, Splice, invalid};
use crate::body::edit::rewrite_tag;

pub(super) fn update(
    page: &Geometry<'_>,
    changes: &[(P, String)],
    source: &str,
    edits: &mut Vec<Splice>,
) -> Result<Option<String>> {
    let requested = |key| changes.iter().find(|p| p.0 == key).map(|p| p.1.as_str());
    let count = requested(P::Columns);
    let gap = requested(P::Gap);
    let separator = requested(P::Separator);
    if count.is_none() && gap.is_none() && separator.is_none() {
        return Ok(None);
    }
    if page.has_explicit_columns() && (count.is_some() || gap.is_some()) {
        return Err(invalid("page columns have explicit widths"));
    }
    let p = page.prefixes_for(P::Columns);
    let s = p.prefix(Ns::Style);
    let mut child = None;
    if let Some(enabled) = separator {
        if let Some(tag) = page.separator {
            let style = if enabled == "true" { "solid" } else { "none" };
            let updated = rewrite_tag(
                tag,
                page.prefixes_for(P::Separator),
                &[(Ns::Style, "style", Some(style.to_owned()))],
            );
            super::replace(source, edits, tag, updated, None);
        } else if enabled == "true" {
            child = Some(format!(
                r#"<{s}:column-sep {s}:width="0.5pt" {s}:style="solid"/>"#
            ));
        }
    }
    let mut attrs = Vec::new();
    if let Some(count) = count.or_else(|| page.columns.is_none().then_some("1")) {
        attrs.push((Ns::Fo, "column-count", Some(count.to_owned())));
    }
    if let Some(gap) = gap {
        attrs.push((Ns::Fo, "column-gap", Some(gap.to_owned())));
    }
    if let Some(tag) = page.columns {
        let updated = if attrs.is_empty() {
            tag.to_owned()
        } else {
            rewrite_tag(tag, p, &attrs)
        };
        super::replace(source, edits, tag, updated, child);
        Ok(None)
    } else {
        if page.layout.is_some() && !p.is_bound(Ns::Fo) {
            return Err(invalid("page columns require a formatting namespace"));
        }
        let tag = rewrite_tag(&format!("<{s}:columns/>"), p, &attrs);
        Ok(Some(super::expand(tag, child)))
    }
}

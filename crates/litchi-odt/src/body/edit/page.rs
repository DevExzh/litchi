//! Splice one page layout into styles.xml and the matching flat projection.

mod columns;
mod height;

use super::{
    Body, BodyEdits, Ns, Result, Splice, end_tag, invalid, open_form, push_attribute, xml,
};
use crate::page_layout::{Geometry, Property as P};
use litchi_odf_common::value::parse_length;

fn expand(tag: String, child: Option<String>) -> String {
    match child {
        Some(child) => format!("{}{child}{}", open_form(&tag), end_tag(&tag)),
        None => tag,
    }
}

pub(super) fn replace(
    source: &str,
    edits: &mut Vec<Splice>,
    old: &str,
    tag: String,
    child: Option<String>,
) {
    let start = old.as_ptr() as usize - source.as_ptr() as usize;
    let end = start + old.len();
    let empty = old.ends_with("/>");
    let bytes = if empty {
        expand(tag, child)
    } else {
        if let Some(bytes) = child {
            edits.push(Splice {
                range: end..end,
                bytes,
                start_tag: false,
            });
        }
        tag
    };
    if old != bytes {
        edits.push(Splice {
            range: start..end,
            bytes,
            start_tag: !empty,
        });
    }
}

impl BodyEdits {
    #[cold]
    #[inline(never)]
    pub(crate) fn set_page(
        &mut self,
        body: Body<'_>,
        page: Geometry<'_>,
        changes: &[(P, String)],
    ) -> Result<()> {
        let prefixes = &page.prefixes;
        let s = prefixes.prefix(Ns::Style);
        let mut props = page
            .properties
            .map_or_else(|| format!("<{s}:page-layout-properties/>"), str::to_owned);
        for (i, (key, value)) in changes.iter().enumerate() {
            let valid = match key {
                P::Columns => value.parse::<u8>().is_ok_and(|n| (1..=45).contains(&n)),
                P::Mirrored => matches!(value.as_str(), "mirrored" | "all"),
                P::Separator => matches!(value.as_str(), "true" | "false"),
                P::Orientation => matches!(value.as_str(), "portrait" | "landscape"),
                P::WritingMode => matches!(value.as_str(), "lr-tb" | "rl-tb"),
                P::NumberFormat => matches!(value.as_str(), "1" | "i" | "I" | "a" | "A"),
                _ => parse_length(value).is_ok(),
            };
            if !valid || changes[..i].iter().any(|(p, _)| p == key) {
                return Err(invalid("invalid or repeated page property"));
            }
        }
        if changes.iter().any(|(k, _)| *k == P::Gutter)
            && !prefixes.is_bound(Ns::Loext)
            && !props.contains("xmlns:loext")
        {
            let end = props.len() - if props.ends_with("/>") { 2 } else { 1 };
            props.insert_str(end, &format!(r#" xmlns:loext="{}""#, Ns::Loext.uri()));
        }
        let mut set = |ns, local, value: Option<&str>| {
            let name = format!("{}:{local}", prefixes.prefix(ns));
            if let Some((whole, raw)) = xml::attribute_span(&props, &name) {
                if let Some(value) = value {
                    props.replace_range(raw, value);
                } else {
                    props.replace_range(whole.start - 1..whole.end, "");
                }
            } else if let Some(value) = value {
                let mut pair = String::new();
                push_attribute(&mut pair, prefixes, ns, local, value);
                let end = props.len() - if props.ends_with("/>") { 2 } else { 1 };
                props.insert_str(end, &pair);
            }
        };
        // Expand shorthand before changing a side. Keep all three other
        // effective margins even when the source also carries side values.
        if changes.iter().any(|(k, _)| {
            matches!(
                k,
                P::Top | P::Bottom | P::Left | P::Right | P::Header | P::Footer
            )
        }) && let Some(tag) = page.properties
            && xml::attributes(tag).any(|(k, _)| prefixes.is(k.as_bytes(), Ns::Fo, "margin"))
        {
            let margin = page
                .get(P::Top)
                .ok_or_else(|| invalid("missing page margin"))?;
            parse_length(&margin).map_err(|_| invalid("unsupported page margin"))?;
            set(Ns::Fo, "margin", None);
            for key in [P::Top, P::Bottom, P::Left, P::Right] {
                set(Ns::Fo, key.attribute().1, Some(&margin));
            }
        }
        let mut usage = None;
        for (key, value) in changes {
            if *key == P::Mirrored {
                if !page.supports(*key) {
                    return Err(invalid("cannot change a left-only or right-only layout"));
                }
                usage = Some(value);
                continue;
            }
            let (ns, local) = key.attribute();
            if !page.supports(*key) {
                return Err(invalid("unbound page property namespace"));
            }
            if !matches!(key, P::Columns | P::Gap | P::Separator) {
                set(ns, local, Some(value));
            }
        }
        // Attribute spacing from a pretty printer may need compacting for
        // the authored fragment audit. Leave ordinary attributes byte-exact.
        let mirror_only = matches!(changes, [(P::Mirrored, _)]);
        if !mirror_only
            && (props.contains(['\n', '\t', '\r'])
                || ["  ", " =", "= ", " />", " >"]
                    .iter()
                    .any(|v| props.contains(v)))
        {
            props = super::normalize_tag(&props);
        }
        let mut edits = Vec::new();
        let regions = height::update(&page, changes, body.styles, &mut edits)?;
        let columns = columns::update(&page, changes, body.styles, &mut edits)?;
        let layout_tag = |tag: &str| {
            if let Some(usage) = usage {
                super::rewrite_tag(
                    tag,
                    prefixes,
                    &[(Ns::Style, "page-usage", Some(usage.clone()))],
                )
            } else {
                super::normalize_tag(tag)
            }
        };
        if let Some(tag) = page.properties {
            if let Some(layout) = page.layout
                && usage.is_some()
            {
                replace(body.styles, &mut edits, layout, layout_tag(layout), None);
            }
            replace(body.styles, &mut edits, tag, props, columns);
        } else {
            let mut props = expand(props, columns);
            props.push_str(&regions);
            if let Some(tag) = page.layout {
                replace(body.styles, &mut edits, tag, layout_tag(tag), Some(props));
            } else {
                let start = layout_tag(&format!(r#"<{s}:page-layout {s}:name="pm1">"#));
                let layout = format!("{start}{props}</{s}:page-layout>");
                let master =
                    format!(r#"<{s}:master-page {s}:name="Standard" {s}:page-layout-name="pm1"/>"#);
                replace(
                    body.styles,
                    &mut self.named_splices,
                    page.masters,
                    super::normalize_tag(page.masters),
                    Some(master),
                );
                replace(
                    body.styles,
                    &mut edits,
                    page.automatic,
                    super::normalize_tag(page.automatic),
                    Some(layout),
                );
            }
        }
        if self.styles.shared {
            let error = || invalid("missing matching automatic styles in flat document");
            let anchor = match body.tree.automatic_insert {
                super::AutomaticInsert::Expand(start, _) => start,
                super::AutomaticInsert::Before(end) => end,
                _ => return Err(error()),
            };
            let styles_anchor = body.tree.shared_automatic.as_ref().ok_or_else(error)?.start;
            let delta = anchor as isize - styles_anchor as isize;
            for splice in &edits {
                let start = splice
                    .range
                    .start
                    .checked_add_signed(delta)
                    .ok_or_else(error)?;
                let target = start..start + splice.range.len();
                if body.content.get(target.clone()) != Some(&body.styles[splice.range.clone()]) {
                    return Err(error());
                }
                self.document_splices.push(Splice {
                    range: target,
                    bytes: splice.bytes.clone(),
                    start_tag: splice.start_tag,
                });
            }
        }
        self.named_splices.extend(edits);
        Ok(())
    }
}

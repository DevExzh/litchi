//! Splice one page layout into styles.xml and the matching flat projection.

use super::{Body, BodyEdits, Ns, Result, end_tag, invalid, open_form, push_attribute, xml};
use crate::page_layout::{Geometry, Property as P};
use litchi_odf_common::value::parse_length;

fn splice(tag: &str, mut range: std::ops::Range<usize>, child: String) -> super::Splice {
    let bytes = if tag.ends_with("/>") {
        format!(
            "{}{child}{}",
            open_form(&super::normalize_tag(tag)),
            end_tag(tag)
        )
    } else {
        range.start = range.end;
        child
    };
    super::Splice {
        range,
        bytes,
        start_tag: false,
    }
}

impl BodyEdits {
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
                P::Orientation => matches!(value.as_str(), "portrait" | "landscape"),
                P::WritingMode => matches!(value.as_str(), "lr-tb" | "rl-tb"),
                P::NumberFormat => matches!(value.as_str(), "1" | "i" | "I" | "a" | "A"),
                _ => parse_length(value).is_ok(),
            };
            if !valid || changes[..i].iter().any(|(p, _)| p == key) {
                return Err(invalid("invalid or repeated page property"));
            }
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
        if changes
            .iter()
            .any(|(k, _)| k.attribute().1.starts_with("margin-"))
            && let Some(tag) = page.properties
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
        for (key, value) in changes {
            let (ns, local) = key.attribute();
            if !prefixes.is_bound(ns) || !prefixes.is_bound(Ns::Style) {
                return Err(invalid("unbound page property namespace"));
            }
            set(ns, local, Some(value));
        }
        // Attribute spacing from a pretty printer may need compacting for
        // the authored fragment audit. Leave ordinary attributes byte-exact.
        if props.contains(['\n', '\t', '\r'])
            || ["  ", " =", "= ", " />", " >"]
                .iter()
                .any(|v| props.contains(v))
        {
            props = super::normalize_tag(&props);
        }
        let range = |tag: &str| {
            let start = tag.as_ptr() as usize - body.styles.as_ptr() as usize;
            start..start + tag.len()
        };
        let splice = if let Some(tag) = page.properties {
            super::Splice {
                range: range(tag),
                bytes: props,
                start_tag: !tag.ends_with("/>"),
            }
        } else if let Some(tag) = page.layout {
            splice(tag, range(tag), props)
        } else {
            let layout = format!(r#"<{s}:page-layout {s}:name="pm1">{props}</{s}:page-layout>"#);
            let master =
                format!(r#"<{s}:master-page {s}:name="Standard" {s}:page-layout-name="pm1"/>"#);
            self.named_splices
                .push(splice(page.masters, range(page.masters), master));
            splice(page.automatic, range(page.automatic), layout)
        };
        if self.styles.shared {
            let error = || invalid("missing matching automatic styles in flat document");
            let anchor = match body.tree.automatic_insert {
                super::AutomaticInsert::Expand(start, _) => start,
                super::AutomaticInsert::Before(end) => end,
                _ => return Err(error()),
            };
            let styles_anchor = body.tree.shared_automatic.as_ref().ok_or_else(error)?.start;
            let delta = anchor as isize - styles_anchor as isize;
            let start = splice
                .range
                .start
                .checked_add_signed(delta)
                .ok_or_else(error)?;
            let target = start..start + splice.range.len();
            if body.content.get(target.clone()) != Some(&body.styles[splice.range.clone()]) {
                return Err(error());
            }
            self.flat_page = Some(super::Splice {
                range: target,
                bytes: splice.bytes.clone(),
                start_tag: splice.start_tag,
            });
        }
        self.named_splices.push(splice);
        Ok(())
    }
}

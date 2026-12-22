//! Copy-on-write automatic text styles for spreadsheet spans.

use super::super::{
    OFFICE, STYLE, SVG, Splice, append_automatic_styles, escape_xml, render_tag, tag_parts,
};
use super::{Arc, Result, Span, attribute, descendants, invalid_error, is_element};
use crate::advanced::{invalid, scan_part, validate_token, write_style_open};
use std::collections::BTreeMap;

/// Character attributes of an ODF text style.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Property {
    Weight,
    Slant,
    Strike,
    Underline,
    UnderlineType,
    Position,
    Size,
    Color,
    Family,
    FontName,
}

static NAMES: &[&str] = &[
    "fo:font-weight",
    "fo:font-style",
    "style:text-line-through-style",
    "style:text-underline-style",
    "style:text-underline-type",
    "style:text-position",
    "fo:font-size",
    "fo:color",
    "fo:font-family",
    "style:font-name",
];

// Keep producer extensions in source order and put the editable fields in
// registry order. The same assignments in any order share an automatic style.
fn canonicalize(attrs: &mut [(String, String)]) {
    let mut end = attrs.len();
    for &key in NAMES.iter().rev() {
        if let Some(i) = attrs[..end].iter().position(|(k, _)| k == key) {
            attrs[i..end].rotate_left(1);
            end -= 1;
        }
    }
}

#[derive(Debug, Default)]
pub(super) struct Style {
    automatic: bool,
    parent: Option<String>,
    attributes: Vec<(String, String)>,
    base: Option<Arc<Style>>,
    opaque: bool,
}

impl Style {
    pub(super) fn get(&self, key: Property) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(k, _)| k == NAMES[key as usize])
            .map(|(_, v)| v.as_str())
            .or_else(|| self.base.as_ref()?.get(key))
    }
}

#[derive(Default)]
pub(super) struct Styles {
    names: BTreeMap<String, usize>,
    entries: Vec<Arc<Style>>,
}

impl Styles {
    pub(super) fn read(xml: &str, spans: &[Span], common: Option<&str>) -> Result<Self> {
        let mut styles = Self::default();
        if let Some(part) = common {
            styles.collect(part, &scan_part(part, true)?, false)?;
        }
        styles.collect(xml, spans, true)?;
        Ok(styles)
    }

    fn collect(&mut self, xml: &str, spans: &[Span], content: bool) -> Result<()> {
        for (i, s) in spans.iter().enumerate() {
            if !is_element(s, STYLE, "style")
                || attribute(xml, s, b"style:family")?.as_deref() != Some("text")
            {
                continue;
            }
            let Some(owner) = s.parent.map(|p| &spans[p]) else {
                continue;
            };
            let automatic = content && is_element(owner, OFFICE, "automatic-styles");
            if !automatic && !is_element(owner, OFFICE, "styles") {
                continue;
            }
            let Some(name) = attribute(xml, s, b"style:name")? else {
                continue;
            };
            let parent = attribute(xml, s, b"style:parent-style-name")?;
            let base = parent
                .as_deref()
                .and_then(|n| self.get(n))
                .filter(|s| !s.automatic && s.base.is_none());
            let mut style = Style {
                parent,
                base,
                automatic,
                ..Style::default()
            };
            for (_, child) in descendants(spans, i) {
                if child.parent == Some(i) && is_element(child, STYLE, "text-properties") {
                    style.attributes = tag_parts(&xml[child.start..child.tag_end])?.1;
                    canonicalize(&mut style.attributes);
                } else {
                    style.opaque = true;
                }
            }
            self.names.insert(name, self.entries.len());
            self.entries.push(Arc::new(style));
        }
        Ok(())
    }

    pub(super) fn get(&self, name: &str) -> Option<Arc<Style>> {
        self.entries.get(*self.names.get(name)?).cloned()
    }

    #[inline(never)]
    pub(super) fn derive(
        &self,
        xml: &str,
        spans: &[Span],
        name: Option<&str>,
        changes: &[(Property, Option<String>)],
        edits: &mut Vec<Splice>,
    ) -> Result<Option<String>> {
        if changes.is_empty() {
            return Ok(name.map(str::to_owned));
        }
        let (parent, mut attrs) = if let Some(n) = name {
            let old = self
                .get(n)
                .ok_or_else(|| invalid_error("missing ODS run style"))?;
            if old.automatic {
                if old.opaque {
                    return invalid("cannot copy an ODS run style with additional elements");
                }
                (old.parent.clone(), old.attributes.clone())
            } else {
                (Some(n.to_owned()), Vec::new())
            }
        } else {
            (None, Vec::new())
        };
        for (key, value) in changes {
            if *key == Property::FontName
                && let Some(family) = value
            {
                ensure_face(xml, spans, family, edits)?;
            }
            let key = NAMES[*key as usize];
            attrs.retain(|(k, _)| k != key);

            if let Some(v) = value {
                validate_token(v, "run property")?;
                attrs.push((key.to_owned(), v.clone()));
            }
        }
        if attrs.is_empty() {
            return Ok(parent);
        }
        canonicalize(&mut attrs);
        for (n, &index) in &self.names {
            let s = &self.entries[index];
            if s.automatic && !s.opaque && s.parent == parent && s.attributes == attrs {
                return Ok(Some(n.clone()));
            }
        }
        let name = (1..=self.names.len() + 1)
            .map(|i| format!("Litchi_T{i}"))
            .find(|n| !self.names.contains_key(n))
            .ok_or_else(|| invalid_error("no unused ODS text style name"))?;
        let mut markup = String::new();
        write_style_open(&mut markup, &name, "text", parent.as_deref(), None)?;
        markup.push_str(&render_tag("style:text-properties", &attrs, true));
        markup.push_str("</style:style>");
        let (range, style) = append_automatic_styles(xml, spans, markup)?;
        if let Some((at, faces)) = edits.last_mut()
            && range.is_empty()
            && *at == range
        {
            // A document without either container inserts both before the body.
            faces.extend(style);
        } else {
            edits.push((range, style));
        }
        Ok(Some(name))
    }
}

// Calc resolves the run font through the content part's face declarations.
#[inline(never)]
fn ensure_face(xml: &str, spans: &[Span], family: &str, edits: &mut Vec<Splice>) -> Result<()> {
    let escaped = escape_xml(family);
    let face = format!(
        r#"<style:font-face xmlns:style="{STYLE}" xmlns:svg="{SVG}" style:name="{escaped}" svg:font-family="{escaped}"/>"#
    );
    if let Some((i, owner)) = spans
        .iter()
        .enumerate()
        .find(|(_, s)| s.parent == Some(0) && is_element(s, OFFICE, "font-face-decls"))
    {
        for (_, s) in descendants(spans, i)
            .filter(|(_, s)| s.parent == Some(i) && is_element(s, STYLE, "font-face"))
        {
            if attribute(xml, s, b"style:name")?.as_deref() == Some(family) {
                if attribute(xml, s, b"svg:font-family")?
                    .is_some_and(|name| name.trim_matches(['\'', '"']) != family)
                {
                    return invalid("the requested ODS font name is bound to another family");
                }
                return Ok(());
            }
        }
        let tag = &xml[owner.start..owner.tag_end];
        if let Some(start) = tag.strip_suffix("/>") {
            edits.push((
                owner.start..owner.end,
                format!("{start}>{face}</{}>", tag_parts(tag)?.0).into_bytes(),
            ));
        } else {
            edits.push((owner.close_start..owner.close_start, face.into_bytes()));
        }
    } else {
        let at = spans
            .iter()
            .find(|s| {
                s.parent == Some(0)
                    && (is_element(s, OFFICE, "automatic-styles") || is_element(s, OFFICE, "body"))
            })
            .ok_or_else(|| invalid_error("missing ODS body"))?
            .start;
        edits.push((
            at..at,
            format!("<office:font-face-decls>{face}</office:font-face-decls>").into_bytes(),
        ));
    }
    Ok(())
}

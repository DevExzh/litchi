//! Copy-on-write automatic text styles for spreadsheet spans.

use super::super::{
    OFFICE, STYLE, SVG, Splice, append_automatic_styles, escape_xml, render_tag, tag_parts,
};
use super::{Result, Span, attribute, container, descendants, invalid_error, is_element};
use crate::advanced::{invalid, scan_part, validate_token, write_style_open};
use std::collections::BTreeMap;

/// Character attributes of an ODF text style.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[non_exhaustive]
pub enum Property {
    Weight,
    Slant,
    Size,
    Family,
    FontName,
    Strike,
    Underline,
    UnderlineType,
    Position,
    Color,
    StrikeType,
    StrikeWidth,
    StrikeText,
    UnderlineWidth,
}

// In Property order. The script columns are Western, Asian and complex.
static SCRIPT_NAMES: [[&str; 3]; 5] = [
    [
        "fo:font-weight",
        "style:font-weight-asian",
        "style:font-weight-complex",
    ],
    [
        "fo:font-style",
        "style:font-style-asian",
        "style:font-style-complex",
    ],
    [
        "fo:font-size",
        "style:font-size-asian",
        "style:font-size-complex",
    ],
    [
        "fo:font-family",
        "style:font-family-asian",
        "style:font-family-complex",
    ],
    [
        "style:font-name",
        "style:font-name-asian",
        "style:font-name-complex",
    ],
];

static COMMON_NAMES: [&str; 9] = [
    "style:text-line-through-style",
    "style:text-underline-style",
    "style:text-underline-type",
    "style:text-position",
    "fo:color",
    "style:text-line-through-type",
    "style:text-line-through-width",
    "style:text-line-through-text",
    "style:text-underline-width",
];

fn script(text: &str) -> usize {
    for ch in text.chars() {
        match ch as u32 {
            0x2e80..=0xa4cf
            | 0xac00..=0xd7ff
            | 0xf900..=0xfaff
            | 0xff01..=0xffef
            | 0x1100..=0x11ff
            | 0x1b000..=0x1b2ff
            | 0x20000..=0x323af => return 1,
            0x0590..=0x109f
            | 0x1780..=0x18af
            | 0xfb1d..=0xfdff
            | 0xfe70..=0xfefc
            | 0x11000..=0x11fff
            | 0x1e900..=0x1eeff => return 2,
            _ if ch.is_alphabetic() => break,
            _ => {},
        }
    }
    0
}

impl Property {
    fn names(self) -> &'static [&'static str] {
        let i = self as usize;
        if i < SCRIPT_NAMES.len() {
            &SCRIPT_NAMES[i]
        } else {
            std::slice::from_ref(&COMMON_NAMES[i - SCRIPT_NAMES.len()])
        }
    }

    fn replaces(self, name: &str) -> bool {
        match self {
            Self::Strike => name.starts_with("style:text-line-through-"),
            Self::Underline => name.starts_with("style:text-underline-"),
            Self::Color => matches!(name, "style:use-window-font-color" | "fo:color"),
            Self::Size if name.starts_with("style:font-size-rel") => true,
            Self::FontName if name.starts_with("style:font-") => {
                let tail = &name["style:font-".len()..];
                tail.starts_with("name")
                    || tail.starts_with("family-generic")
                    || tail.starts_with("charset")
                    || tail.starts_with("pitch")
                    || tail.starts_with("style-name")
            },
            _ => self.names().contains(&name),
        }
    }
}

// Keep producer extensions in source order and put the editable fields in
// registry order. The same assignments in any order share an automatic style.
fn canonicalize(attrs: &mut [(String, String)]) {
    let mut end = attrs.len();
    for &key in SCRIPT_NAMES
        .as_flattened()
        .iter()
        .chain(&COMMON_NAMES)
        .rev()
    {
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
    opaque: bool,
}

impl Style {
    #[inline(never)]
    fn get(&self, name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(k, _)| k == name)
            .map(|(_, v)| v.as_str())
    }
}

#[derive(Debug, Default)]
pub(super) struct Styles {
    names: BTreeMap<String, usize>,
    entries: Vec<Style>,
}

impl Styles {
    pub(super) fn property(&self, mut i: usize, key: Property, text: &str) -> Option<&str> {
        let names = key.names();
        let col = if names.len() == 1 { 0 } else { script(text) };
        // Resolve after collecting both parts. Parents may follow children,
        // and a cycle cannot extend the walk beyond the style inventory.
        for _ in 0..self.entries.len() {
            let style = self.entries.get(i)?;
            if key == Property::Color
                && matches!(style.get("style:use-window-font-color"), Some("true" | "1"))
            {
                return None;
            }
            if let Some(value) = style.get(names[col]) {
                return Some(value);
            }
            if key == Property::Family && style.get(Property::FontName.names()[col]).is_some() {
                return None;
            }
            i = self.index(style.parent.as_ref()?)?;
        }
        None
    }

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
            let mut style = Style {
                parent,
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
            self.entries.push(style);
        }
        Ok(())
    }

    #[inline(never)]
    pub(super) fn index(&self, name: &str) -> Option<usize> {
        self.names.get(name).copied()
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
                .index(n)
                .and_then(|i| self.entries.get(i))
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
            attrs.retain(|(name, _)| !key.replaces(name));
            if let Some(v) = value {
                validate_token(v, "run property")?;
                for &name in key.names() {
                    attrs.push((name.to_owned(), v.clone()));
                }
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
            .find(|n| self.index(n).is_none())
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
    if let Some(i) = container(spans, "font-face-decls") {
        let owner = &spans[i];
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
        let i = container(spans, "automatic-styles")
            .or_else(|| container(spans, "body"))
            .ok_or_else(|| invalid_error("missing ODS body"))?;
        let at = spans[i].start;
        edits.push((
            at..at,
            format!("<office:font-face-decls>{face}</office:font-face-decls>").into_bytes(),
        ));
    }
    Ok(())
}

//! Ruby annotations in content order, including those inside spans and links.

use std::collections::BTreeMap;
use std::ops::Range;

use super::{
    Body, BodyEdits, Claim, NodeId, Ns, Result, Splice, direct_children, end_tag, invalid,
    normalize_tag, open_form, xml,
};
use crate::ruby::Annotation;
use crate::ruby_family::{self, Alignment, Position, Properties, Style};

/// Ruby pairs and their common and automatic styles.
#[derive(Debug, Default)]
pub struct Rubies {
    annotations: Vec<Annotation>,
    styles: BTreeMap<String, Style>,
    ranges: Vec<Range<usize>>,
}

impl Rubies {
    /// Read the ruby annotations of a body in document order.
    pub fn build(body: Body<'_>) -> Result<Self> {
        let content = body.content();
        if !content.contains("ruby") {
            return Ok(Self::default());
        }
        let annotations = crate::ruby::parse_rubies(content)?;
        if annotations.is_empty() {
            return Ok(Self::default());
        }
        let ranges = ruby_family::ranges(content)?;
        if ranges.len() != annotations.len() {
            return Err(invalid("inconsistent ODT ruby annotation ranges"));
        }
        let mut styles = BTreeMap::new();
        for xml in [body.styles, content] {
            for style in ruby_family::parse_ruby_styles(xml)?.styles {
                styles.insert(style.name.clone(), style);
            }
        }
        Ok(Self {
            annotations,
            styles,
            ranges,
        })
    }

    /// The base text, reading and style references of each annotation.
    #[must_use]
    pub fn annotations(&self) -> &[Annotation] {
        &self.annotations
    }

    /// The style named by a ruby annotation. Automatic styles take precedence.
    #[must_use]
    pub fn style(&self, name: &str) -> Option<&Style> {
        self.styles.get(name)
    }
}

/// Changes to a ruby annotation. Omitted fields keep their source values.
#[derive(Default, Debug, Clone)]
pub struct RubyUpdate {
    /// Replace the base with plain text. Equal text keeps its inline markup.
    pub base: Option<String>,
    /// The pronunciation.
    pub text: Option<String>,
    /// An existing ruby style, or `Some(None)` to clear the reference.
    pub style: Option<Option<String>>,
    /// The pronunciation's character style, or `Some(None)` to clear it.
    pub text_style: Option<Option<String>>,
    /// Position override for this annotation alone.
    pub position: Option<Position>,
    /// Alignment override for this annotation alone.
    pub alignment: Option<Alignment>,
}

impl BodyEdits {
    pub(crate) fn set_ruby(
        &mut self,
        body: Body<'_>,
        index: usize,
        update: &RubyUpdate,
    ) -> Result<()> {
        if self.rubies.is_none() {
            self.rubies = Some(Box::new(Rubies::build(body)?));
        }
        let rubies = self
            .rubies
            .as_deref()
            .ok_or_else(|| invalid("missing ODT ruby index"))?;
        let old = rubies
            .annotations
            .get(index)
            .ok_or_else(|| invalid("ODT ruby annotation does not exist"))?;
        let range = rubies.ranges[index].clone();
        let mut name = update
            .style
            .as_ref()
            .map_or(old.style_name(), Option::as_deref);
        let text_style = update
            .text_style
            .as_ref()
            .map_or(old.text_style_name(), Option::as_deref);
        let style = name.and_then(|name| rubies.style(name));
        if name != old.style_name() && name.is_some() && style.is_none() {
            return Err(invalid("unknown ODT ruby style"));
        }
        if text_style != old.text_style_name()
            && let Some(name) = text_style
        {
            let character = body
                .automatic_style(name)
                .or_else(|| body.common_style(name));
            if character.and_then(|style| style.family()).as_deref() != Some("text") {
                return Err(invalid("unknown ODT ruby character style"));
            }
        }
        let current = style.and_then(|s| s.properties.clone()).unwrap_or_default();
        let properties = Properties {
            position: update.position.or(current.position),
            alignment: update.alignment.or(current.alignment),
        };
        let mut derived = None;
        if current != properties {
            let mut number = self.styles.counter;
            let fresh = loop {
                number += 1;
                let candidate = format!("litchi_Ru{number}");
                if rubies.style(&candidate).is_none()
                    && body.automatic_style(&candidate).is_none()
                    && body.common_style(&candidate).is_none()
                {
                    break candidate;
                }
            };
            let mut new = Style::new(fresh, Some(properties))?;
            new.parent_style_name = style.and_then(|s| s.parent_style_name.clone());
            derived = Some((number, new.to_xml_fragment()?, new.name));
            name = derived.as_ref().map(|(_, _, name)| name.as_str());
        }
        let base = update.base.as_deref().filter(|base| *base != old.base());
        let text = update.text.as_deref().filter(|text| *text != old.text());
        if base.is_none()
            && text.is_none()
            && name == old.style_name()
            && text_style == old.text_style_name()
        {
            return Ok(());
        }
        let original = &body.content()[range.clone()];
        let start = xml::tag_end(original.as_bytes(), 0)
            .ok_or_else(|| invalid("invalid ODT ruby start"))?;
        let end = original
            .rfind('<')
            .ok_or_else(|| invalid("invalid ODT ruby end"))?;
        let children = direct_children(&original[start..end])?;
        let [(_, base_range), (_, text_range)] = children.as_slice() else {
            return Err(invalid("invalid ODT ruby children"));
        };
        // Splice only the changed child or start tag. This also keeps namespace
        // bindings on a rich base, even when the producer used local prefixes.
        let mut edits = Vec::new();
        let offset = range.start + start;
        if text.is_some() || text_style != old.text_style_name() {
            let reading = text.unwrap_or(old.text());
            xml::check_text(reading, "ruby text")?;
            let raw = &original[start + text_range.start..start + text_range.end];
            let close = xml::tag_end(raw.as_bytes(), 0)
                .ok_or_else(|| invalid("missing ODT ruby text tag"))?;
            let mut bytes = open_form(&normalize_tag(&raw[..close]));
            if let Some(style) = text_style {
                ruby_family::validate_style_name(style, "ruby text style")?;
            }
            if text_style != old.text_style_name() {
                set_style(&mut bytes, body, text_style);
            }
            let closing = end_tag(&bytes);
            bytes.push_str(&litchi_core::xml::escape_xml(reading).replace('\r', "&#13;"));
            bytes.push_str(&closing);
            edits.push(Splice {
                range: offset + text_range.start..offset + text_range.end,
                bytes,
                start_tag: false,
            });
        }
        if let Some(base) = base {
            xml::check_text(base, "ruby base")?;
            let mut bytes = format!(r#"<text:ruby-base xmlns:text="{}">"#, Ns::Text.uri());
            for (i, part) in base.split('\r').enumerate() {
                if i > 0 {
                    bytes.push_str("&#13;");
                }
                xml::encode_text_with_prefix(&mut bytes, "text", part);
            }
            bytes.push_str("</text:ruby-base>");
            edits.push(Splice {
                range: offset + base_range.start..offset + base_range.end,
                bytes,
                start_tag: false,
            });
        }
        if name != old.style_name() {
            let mut bytes = normalize_tag(&original[..start]);
            set_style(&mut bytes, body, name);
            edits.push(Splice {
                range: range.start..offset,
                bytes,
                start_tag: true,
            });
        }
        let pseudo = NodeId(u32::MAX / 2 - u32::try_from(self.ruby_edits.len()).unwrap_or(0));
        self.claim(body, pseudo, range, Claim::Whole)?;
        if let Some((number, definition, _)) = derived {
            self.styles.counter = number;
            self.styles.definitions.push(definition);
        }
        self.ruby_edits.extend(edits);
        Ok(())
    }
}

fn set_style(bytes: &mut String, body: Body<'_>, name: Option<&str>) {
    // The validated ruby start tag allows only namespace declarations
    // and a text:style-name reference.
    let attribute = xml::attributes(bytes).find_map(|(key, _)| {
        (!key.starts_with("xmlns:") && key.ends_with(":style-name")).then(|| key.to_owned())
    });
    if let Some(key) = attribute
        && let Some((span, _)) = xml::attribute_span(bytes, &key)
    {
        bytes.replace_range(span.start - 1..span.end, "");
    }
    if let Some(name) = name {
        let prefix = xml::tag_name(bytes)
            .split_once(':')
            .map_or(body.prefixes().prefix(Ns::Text), |(prefix, _)| prefix);
        let attr = format!(r#" {prefix}:style-name="{name}""#);
        bytes.insert_str(bytes.len() - 1, &attr);
    }
}

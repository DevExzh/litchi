//! Ruby annotations in content order, including those inside spans and links.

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
    styles: ruby_family::BodyStyles,
    ranges: Vec<(Range<usize>, bool)>,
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
        let styles = ruby_family::BodyStyles::read(body.styles, content)?;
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
        self.styles.style(name)
    }

    /// Effective properties of a body ruby, including parent and default styles.
    #[must_use]
    pub fn properties(&self, name: Option<&str>) -> Properties {
        self.styles.resolve(name).0
    }
}

/// Changes to a ruby annotation. Omitted fields keep their source values.
#[derive(Default, Debug, Clone)]
pub struct RubyUpdate {
    /// Replace plain text, spans and whitespace controls. Equal text keeps all markup.
    /// Other content in the base prevents replacement.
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
        let (range, plain_base) = rubies.ranges[index].clone();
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
            if !rubies.styles.character.contains(name) {
                return Err(invalid("unknown ODT ruby character style"));
            }
        }
        let (current, opaque) = rubies.styles.resolve(name);
        let properties = Properties {
            position: update.position.or(current.position),
            alignment: update.alignment.or(current.alignment),
        };
        if (name != old.style_name() || current != properties)
            && (opaque || rubies.styles.resolve(old.style_name()).1)
        {
            return Err(unsupported(
                "the ruby style contains properties that cannot be reproduced",
            ));
        }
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
            let raw = &original[start + text_range.start..start + text_range.end];
            let close = xml::tag_end(raw.as_bytes(), 0)
                .ok_or_else(|| invalid("missing ODT ruby text tag"))?;
            let mut bytes = normalize_tag(&raw[..close]);
            if let Some(style) = text_style {
                ruby_family::validate_style_name(style, "ruby text style")?;
            }
            if text_style != old.text_style_name() {
                set_style(&mut bytes, raw, text_style)?;
            }
            let mut end = offset + text_range.start + close;
            if let Some(reading) = text {
                xml::check_text(reading, "ruby text")?;
                bytes = open_form(&bytes);
                let closing = end_tag(&bytes);
                // Ruby text is character data only. Keep whitespace even in
                // otherwise empty readings and across XML line normalization.
                for ch in reading.chars() {
                    match ch {
                        ' ' => bytes.push_str("&#32;"),
                        '\t' => bytes.push_str("&#9;"),
                        '\n' => bytes.push_str("&#10;"),
                        '\r' => bytes.push_str("&#13;"),
                        _ => xml::escape_into(&mut bytes, ch.encode_utf8(&mut [0; 4])),
                    }
                }
                bytes.push_str(&closing);
                end = offset + text_range.end;
            }
            edits.push(Splice {
                range: offset + text_range.start..end,
                start_tag: text.is_none() && !bytes.ends_with("/>"),
                bytes,
            });
        }
        if let Some(base) = base {
            if !plain_base {
                return Err(unsupported(
                    "replacing the ruby base would remove embedded content",
                ));
            }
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
            if let Some(name) = name {
                ruby_family::validate_style_name(name, "ruby style")?;
            }
            set_style(&mut bytes, original, name)?;
            edits.push(Splice {
                range: range.start..offset,
                bytes,
                start_tag: true,
            });
        }
        let pseudo = NodeId(u32::MAX / 2 - u32::try_from(self.ruby_edits.len()).unwrap_or(0));
        let offset = range.start;
        self.claim(body, pseudo, range, Claim::Whole)?;
        if base.is_some() {
            self.changed_at(body, offset);
        }
        if let Some((number, definition, _)) = derived {
            self.styles.counter = number;
            self.styles.definitions.push(definition);
        }
        self.ruby_edits.extend(edits);
        Ok(())
    }
}

/// Escaping and whitespace controls can exceed the reader's limits even
/// for short inputs. Check all changes together, including nested bases.
pub(super) fn validate_output(source: &str, splices: &[Splice]) -> Result<()> {
    use litchi_core::edit::{Refusal, RefusalKind};
    let too_large = || {
        litchi_core::Error::Refused(Refusal::new(
            RefusalKind::InvalidValue,
            "odt.body.set_ruby",
            "encoded ruby content exceeds ODT reader limits",
        ))
    };
    let len = splices.iter().fold(source.len(), |len, change| {
        len.saturating_sub(change.range.len())
            .saturating_add(change.bytes.len())
    });
    if len > ruby_family::MAX_XML {
        return Err(too_large());
    }
    let mut xml = String::with_capacity(len);
    let mut offset = 0;
    for change in splices {
        xml.push_str(&source[offset..change.range.start]);
        xml.push_str(&change.bytes);
        offset = change.range.end;
    }
    xml.push_str(&source[offset..]);
    ruby_family::ranges(&xml).map_err(|_| too_large())?;
    crate::ruby::parse_rubies(&xml).map_err(|_| too_large())?;
    Ok(())
}

fn unsupported(message: &'static str) -> litchi_core::Error {
    use litchi_core::edit::{Refusal, RefusalKind};
    litchi_core::Error::Refused(Refusal::new(
        RefusalKind::UnsupportedContent,
        "odt.body.set_ruby",
        message,
    ))
}

fn set_style(bytes: &mut String, source: &str, name: Option<&str>) -> Result<()> {
    // The validated ruby start tag allows only namespace declarations
    // and a text:style-name reference.
    let attribute = xml::attributes(bytes).find_map(|(key, _)| {
        (!key.starts_with("xmlns:") && key.ends_with(":style-name")).then(|| key.to_owned())
    });
    if let Some(key) = attribute
        && let Some((span, value)) = xml::attribute_span(bytes, &key)
    {
        if let Some(name) = name {
            bytes.replace_range(value, name);
        } else {
            bytes.replace_range(span.start - 1..span.end, "");
        }
    } else if let Some(name) = name {
        // The validated element prefix is bound to the text namespace.
        // A default namespace never applies to an attribute. In that case
        // choose a local binding that cannot shadow a descendant's prefix.
        let attr = match xml::tag_name(bytes).split_once(':') {
            Some((prefix, _)) => format!(r#" {prefix}:style-name="{name}""#),
            None => {
                let prefix = (0..16)
                    .map(|i| format!("rubyText{i}"))
                    .find(|p| !source.contains(p))
                    .ok_or_else(|| unsupported("no available ruby text prefix"))?;
                format!(
                    r#" xmlns:{prefix}="{}" {prefix}:style-name="{name}""#,
                    Ns::Text.uri()
                )
            },
        };
        let end = bytes.len() - if bytes.ends_with("/>") { 2 } else { 1 };
        bytes.insert_str(end, &attr);
    }
    Ok(())
}

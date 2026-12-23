//! Copy automatic drawing and paragraph styles, preserving unedited properties.

mod prefixes;
pub use prefixes::StyleTags;

use litchi_core::{Error, Result};
use std::ops::Range;

fn invalid(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}

/// Escape an attribute value for double quotes.
pub fn escape_attribute(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for character in text.chars() {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\t' => out.push_str("&#9;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            _ => out.push(character),
        }
    }
    out
}

/// One attribute of a start tag, as written.
struct RawAttribute<'a> {
    key: &'a str,
    value: &'a str,
    quote: char,
}

/// A parsed start tag.
pub struct StartTag<'a> {
    /// Qualified element name.
    pub name: &'a str,
    attributes: Vec<RawAttribute<'a>>,
}

impl<'a> StartTag<'a> {
    /// Read a start tag (`<name a="v">` or `<name a="v"/>`) as written.
    pub fn parse(raw: &'a str) -> Result<Self> {
        let malformed = || invalid("ODP scene start tag is malformed");
        let body = raw.strip_prefix('<').ok_or_else(malformed)?;
        let body = body.strip_suffix('>').ok_or_else(malformed)?;
        let body = body.strip_suffix('/').unwrap_or(body);
        let name_end = body
            .find(|character: char| character.is_ascii_whitespace())
            .unwrap_or(body.len());
        let name = &body[..name_end];
        if name.is_empty() {
            return Err(malformed());
        }
        let mut rest = &body[name_end..];
        let mut attributes = Vec::new();
        loop {
            rest = rest.trim_start_matches(|character: char| character.is_ascii_whitespace());
            if rest.is_empty() {
                break;
            }
            let equals = rest.find('=').ok_or_else(malformed)?;
            let key = rest[..equals].trim_end();
            rest = rest[equals + 1..].trim_start();
            let quote = rest.chars().next().ok_or_else(malformed)?;
            if quote != '"' && quote != '\'' {
                return Err(malformed());
            }
            let value_end = rest[1..].find(quote).ok_or_else(malformed)? + 1;
            let value = &rest[1..value_end];
            rest = &rest[value_end + 1..];
            attributes.push(RawAttribute { key, value, quote });
        }
        Ok(Self { name, attributes })
    }

    /// The qualified key of the first attribute whose local name is
    /// `local`.
    pub fn key_of_local(&self, local: &str) -> Option<&'a str> {
        self.attributes
            .iter()
            .map(|attribute| attribute.key)
            .find(|key| key.rsplit(':').next() == Some(local))
    }

    /// The prefix an `xmlns:` declaration of the tag binds to `uri`.
    pub fn prefix_of(&self, uri: &str) -> Option<&'a str> {
        self.attributes.iter().find_map(|attribute| {
            attribute
                .key
                .strip_prefix("xmlns:")
                .filter(|_| attribute.value == uri)
        })
    }

    /// Write the tag with `changes` applied (`None` removes an attribute;
    /// an absent attribute is appended), as an open tag or a self-closing
    /// one, dropping identity attributes when `strip_ids` is set.
    pub fn write(
        &self,
        changes: &[(String, Option<String>)],
        self_closing: bool,
        strip_ids: bool,
    ) -> String {
        let mut out = String::with_capacity(64);
        out.push('<');
        out.push_str(self.name);
        for attribute in &self.attributes {
            if strip_ids && is_identity(attribute.key) {
                continue;
            }
            if let Some((_, value)) = changes.iter().find(|(key, _)| key == attribute.key) {
                if let Some(value) = value {
                    push_attribute(&mut out, attribute.key, &escape_attribute(value));
                }
                continue;
            }
            if attribute.quote == '\'' && attribute.value.contains('"') {
                push_attribute(
                    &mut out,
                    attribute.key,
                    &attribute.value.replace('"', "&quot;"),
                );
            } else {
                push_attribute(&mut out, attribute.key, attribute.value);
            }
        }
        for (key, value) in changes {
            if self.attributes.iter().any(|attribute| attribute.key == key) {
                continue;
            }
            if let Some(value) = value {
                push_attribute(&mut out, key, &escape_attribute(value));
            }
        }
        out.push_str(if self_closing { "/>" } else { ">" });
        out
    }
}

fn push_attribute(out: &mut String, key: &str, value: &str) {
    out.push(' ');
    out.push_str(key);
    out.push_str("=\"");
    out.push_str(value);
    out.push('"');
}

/// Identity attributes a copied template must not duplicate
/// (`xml:id`, `draw:id`, `text:id`).
fn is_identity(key: &str) -> bool {
    key.ends_with(":id")
}

/// Drop indentation between children of a copied automatic style. The
/// original style stays untouched. Keep whitespace in extension text and
/// leave styles with explicit whitespace rules to the normal XML audit.
fn compact_style(xml: String) -> Result<String> {
    use quick_xml::events::Event;
    if !xml.contains(['\r', '\n']) || xml.contains("xml:space") {
        return Ok(xml);
    }
    let mut reader = quick_xml::Reader::from_str(&xml);
    let mut structural = Vec::new();
    let mut out = String::with_capacity(xml.len());
    loop {
        let start = reader.buffer_position() as usize;
        match reader
            .read_event()
            .map_err(|err| invalid(err.to_string()))?
        {
            Event::Start(tag) => {
                let local = tag.local_name();
                let name = local.as_ref();
                structural.push(
                    name == b"style"
                        || name.ends_with(b"-properties")
                        || name == b"tab-stops"
                        || name.ends_with(b"-complex-color"),
                );
            },
            Event::End(_) => {
                structural.pop();
            },
            Event::Text(text)
                if structural.last() == Some(&true) && text.iter().all(u8::is_ascii_whitespace) =>
            {
                continue;
            },
            Event::Eof => break,
            _ => {},
        }
        out.push_str(&xml[start..reader.buffer_position() as usize]);
    }
    Ok(out)
}
/// A new style properties element carrying `changes`.
pub fn properties_tag(style: &str, kind: &str, changes: &[(String, Option<String>)]) -> String {
    let mut out = format!("<{style}:{kind}");
    for (key, value) in changes {
        if let Some(value) = value {
            out.push(' ');
            out.push_str(key);
            out.push_str("=\"");
            out.push_str(&escape_attribute(value));
            out.push('"');
        }
    }
    out.push_str("/>");
    out
}

/// Byte positions in the original automatic style's XML part.
pub struct StyleSource<'a> {
    /// Unmodified XML part.
    pub xml: &'a str,
    /// Opening tag, including the angle brackets.
    pub start_tag: Range<usize>,
    /// End of the style element.
    pub end: usize,
    /// Whether the element is self-closing.
    pub empty: bool,
    /// Opening tag of the paragraph properties.
    pub paragraph_tag: Option<Range<usize>>,
    /// Opening tag of the other properties group being edited.
    pub property_tag: Option<Range<usize>>,
    /// Insertion point of the second group if absent.
    pub text_insertion: usize,
}

type Property = (String, Option<String>);

/// Set the Western, Asian and complex-script variants of font weight,
/// style or size on a drawing text style, using the document's prefixes.
pub fn set_script_property(
    properties: &mut Vec<Property>,
    style: &str,
    fo: &str,
    local: &str,
    value: &str,
) {
    properties.push((format!("{fo}:{local}"), Some(value.to_owned())));
    for script in ["asian", "complex"] {
        properties.push((format!("{style}:{local}-{script}"), Some(value.to_owned())));
    }
}

/// Derive a named automatic style from a local style or a common parent.
///
/// # Errors
/// Returns an error for invalid tag ranges or malformed source tags.
pub fn copy_style(
    base: Option<StyleSource<'_>>,
    family: &str,
    parent: Option<&str>,
    name: &str,
    (properties, paragraph): (&[Property], &[Property]),
    style: &str,
) -> Result<String> {
    copy_with_tags(
        &StyleTags::default(),
        base,
        family,
        parent,
        name,
        (properties, paragraph),
        style,
    )
}

/// Copy a style using its in-scope attribute names for each changed tag.
///
/// # Errors
/// Refuses a source style with a shadowed prefix or malformed markup.
pub fn copy_with_tags(
    projected: &StyleTags,
    base: Option<StyleSource<'_>>,
    family: &str,
    parent: Option<&str>,
    name: &str,
    (properties, paragraph): (&[Property], &[Property]),
    style: &str,
) -> Result<String> {
    let kind = match family {
        "graphic" | "presentation" => "graphic-properties",
        "drawing-page" => "drawing-page-properties",
        "table-cell" => "table-cell-properties",
        "table-row" => "table-row-properties",
        "table-column" => "table-column-properties",
        _ => "text-properties",
    };
    let graphic = kind != "text-properties";
    let ordered = |paragraph, other| {
        if graphic {
            [other, paragraph]
        } else {
            [paragraph, other]
        }
    };
    let groups = ordered(("paragraph-properties", paragraph), (kind, properties));
    let append = |out: &mut String| {
        for (kind, attrs) in groups {
            if !attrs.is_empty() {
                out.push_str(&properties_tag(style, kind, attrs));
            }
        }
    };
    let Some(base) = base else {
        let mut out = format!(r#"<{style}:style {style}:name="{name}" {style}:family="{family}""#);
        if let Some(parent) = parent {
            out.push_str(&format!(
                r#" {style}:parent-style-name="{}""#,
                escape_attribute(parent)
            ));
        }
        out.push('>');
        append(&mut out);
        out.push_str(&format!("</{style}:style>"));
        return Ok(out);
    };
    let rename = [(format!("{style}:name"), Some(name.to_owned()))];
    let slice = |range| {
        base.xml
            .get(range)
            .ok_or_else(|| invalid("invalid style range"))
    };
    projected.check(base.start_tag.start, base.end)?;
    let opening = |range: Range<usize>| projected.get(range.start).map_or_else(|| slice(range), Ok);
    let raw_start = opening(base.start_tag.clone())?;
    let start = StartTag::parse(raw_start)?;
    if base.empty {
        let mut out = start.write(&rename, false, true);
        append(&mut out);
        out.push_str("</");
        out.push_str(start.name);
        out.push('>');
        return Ok(out);
    }
    let mut out = start.write(&rename, false, true);
    let mut cursor = base.start_tag.end;
    let tag = base.property_tag;
    let mut tags = [base.paragraph_tag.clone(), tag];
    if graphic {
        tags.reverse();
    }
    for (i, ((kind, attrs), tag)) in groups.into_iter().zip(tags).enumerate() {
        let at = if i == 0 { cursor } else { base.text_insertion };
        if attrs.is_empty() {
            continue;
        }
        let tag = tag.unwrap_or(at..at);
        out.push_str(
            base.xml
                .get(cursor..tag.start)
                .ok_or_else(|| invalid("invalid ODP style child order"))?,
        );
        if tag.is_empty() {
            out.push_str(&properties_tag(style, kind, attrs));
        } else {
            let raw = opening(tag.clone())?;
            out.push_str(&StartTag::parse(raw)?.write(attrs, raw.ends_with("/>"), false));
        }
        cursor = tag.end;
    }
    out.push_str(slice(cursor..base.end)?);
    compact_style(out)
}

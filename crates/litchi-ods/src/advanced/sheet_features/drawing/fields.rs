//! Read by expanded name, but keep the producer's spelling when splicing.
use super::super::{
    DRAW, FO, STYLE, SVG, Span, TABLE, TEXT, XLINK, invalid_error, set_attr, tag_parts,
};
use crate::advanced::{
    attribute_field, replace_attribute_value, resolved_attribute, root_namespace_bindings,
};
use litchi_core::{Result, xml::escape_xml};

static NAMESPACES: &[(&str, &str)] = &[
    ("draw", DRAW),
    ("svg", SVG),
    ("table", TABLE),
    ("xlink", XLINK),
    ("style", STYLE),
    ("fo", FO),
    ("text", TEXT),
];

fn parts(key: &str) -> Result<(&'static str, &str)> {
    let (prefix, local) = key
        .split_once(':')
        .ok_or_else(|| invalid_error("missing drawing namespace"))?;
    let (_, uri) = NAMESPACES
        .iter()
        .find(|(p, _)| *p == prefix)
        .ok_or_else(|| invalid_error("unknown drawing namespace"))?;
    Ok((uri, local))
}

pub(in crate::advanced::sheet_features) fn read(
    xml: &str,
    spans: &[Span],
    i: usize,
    key: &str,
) -> Result<Option<String>> {
    let (uri, local) = parts(key)?;
    let s = &spans[i];
    let tag = &xml[s.start..s.tag_end];
    if !tag.contains(local) {
        return Ok(None);
    }
    // The element was already resolved by the worksheet scan. A named
    // attribute with the very same prefix has that namespace too.
    if s.namespace.as_deref() == Some(uri)
        && let Some((prefix, _)) = key.split_once(':')
        && tag[1..]
            .strip_prefix(prefix)
            .is_some_and(|rest| rest.starts_with(':'))
        && let Some(value) = super::attribute(xml, s, key.as_bytes())?
    {
        return Ok(Some(value));
    }
    resolved_attribute(xml, spans, i, uri, local)
}

pub(in crate::advanced::sheet_features) fn name(
    xml: &str,
    spans: &[Span],
    i: usize,
    key: &str,
) -> Result<Option<String>> {
    let (uri, local) = parts(key)?;
    attribute_field(xml, spans, i, uri, local, true)
}

// Sibling frames share their ancestors' bindings. Resolve non-standard
// names with the full namespace reader, and check declarations on each
// frame separately so one frame's aliases cannot affect its neighbours.
#[derive(Default)]
pub(in crate::advanced::sheet_features) struct Scope {
    parent: Option<usize>,
    standard: bool,
    pub(in crate::advanced::sheet_features) graphics:
        Option<std::collections::BTreeMap<String, String>>,
}

fn conventional(prefix: &str, value: &str) -> bool {
    NAMESPACES
        .iter()
        .all(|(p, uri)| (*p == prefix) == (*uri == value))
}

impl Scope {
    #[inline(never)]
    pub(in crate::advanced::sheet_features) fn attributes(
        &mut self,
        xml: &str,
        spans: &[Span],
        i: usize,
    ) -> Result<Vec<(String, String)>> {
        let span = &spans[i];
        if self.parent != span.parent {
            self.parent = span.parent;
            self.standard = true;
            let mut parent = self.parent;
            while let Some(at) = parent {
                let s = &spans[at];
                if xml[s.start..s.tag_end].contains("xmlns:")
                    && !root_namespace_bindings(xml, spans, at)
                        .is_ok_and(|bindings| bindings.iter().all(|(k, v)| conventional(k, v)))
                {
                    self.standard = false;
                    break;
                }
                parent = s.parent;
            }
        }
        let (_, mut fields, _) = tag_parts(&xml[span.start..span.tag_end])?;
        if !self.standard
            || fields.iter().any(|(k, v)| {
                k.strip_prefix("xmlns:")
                    .is_some_and(|p| !conventional(p, v))
            })
        {
            fields.clear();
            for key in [
                "draw:name",
                "draw:style-name",
                "svg:x",
                "svg:y",
                "svg:width",
                "svg:height",
                "table:end-cell-address",
            ] {
                if let Some(value) = read(xml, spans, i, key)? {
                    fields.push((key.into(), value));
                }
            }
        }
        Ok(fields)
    }
}

// Resolve a new attribute against the actual destination, not just the root.
fn binding(
    xml: &str,
    spans: &[Span],
    i: usize,
    key: &str,
) -> Result<(String, Option<&'static str>)> {
    let (uri, local) = parts(key)?;
    let mut owner = Some(i);
    let mut bound = Vec::new();
    while let Some(at) = owner {
        let s = &spans[at];
        if xml[s.start..s.tag_end].contains("xmlns:") {
            for (prefix, value) in root_namespace_bindings(xml, spans, at)? {
                if prefix.is_empty() || bound.contains(&prefix) {
                    continue;
                }
                if value == uri {
                    return Ok((format!("{prefix}:{local}"), None));
                }
                bound.push(prefix);
            }
        }
        owner = s.parent;
    }
    let mut prefix = key.split(':').next().unwrap_or_default().to_owned();
    while bound.contains(&prefix) {
        prefix.push('_');
    }
    Ok((format!("{prefix}:{local}"), Some(uri)))
}

pub(in crate::advanced::sheet_features) fn change(
    xml: &str,
    spans: &[Span],
    i: usize,
    tag: &mut String,
    key: &str,
    value: Option<&str>,
) -> Result<()> {
    if let Some(actual) = name(xml, spans, i, key)? {
        *tag = match value {
            Some(value) => replace_attribute_value(tag, &actual, &escape_xml(value))?,
            None => set_attr(tag, &actual, None)?,
        };
    } else if let Some(value) = value {
        let (key, declare) = binding(xml, spans, i, key)?;
        if let Some(uri) = declare {
            *tag = set_attr(
                tag,
                &format!("xmlns:{}", key.split(':').next().unwrap_or_default()),
                Some(uri),
            )?;
        }
        *tag = set_attr(tag, &key, Some(value))?;
    }
    Ok(())
}

#[inline(never)]
pub(in crate::advanced::sheet_features) fn graphics(
    xml: &str,
    spans: &[Span],
) -> std::collections::BTreeMap<String, String> {
    let mut styles = std::collections::BTreeMap::new();
    for (i, s) in spans.iter().enumerate() {
        if super::is_element(s, STYLE, "style")
            && read(xml, spans, i, "style:family")
                .ok()
                .flatten()
                .as_deref()
                == Some("graphic")
            && let Some(name) = read(xml, spans, i, "style:name").ok().flatten()
            && let Some(child) = super::direct(spans, i, STYLE, "graphic-properties").first()
        {
            // Many shapes can reference a single automatic style.
            let mut attributes = Vec::new();
            for key in [
                "draw:fill",
                "draw:fill-color",
                "draw:stroke",
                "svg:stroke-color",
                "svg:stroke-width",
            ] {
                if let Ok(Some(value)) = read(xml, spans, *child, key) {
                    attributes.push((key.into(), value));
                }
            }
            styles.insert(
                name,
                super::super::render_tag("style:graphic-properties", &attributes, true),
            );
        }
    }
    styles
}

// A copied style retains its element names and declarations. Match updates
// to the names on its property tag, including bindings local to that tag.
pub(super) fn properties(
    xml: &str,
    spans: &[Span],
    style: usize,
    tag: Option<&std::ops::Range<usize>>,
    keys: &[super::Property],
) -> Result<Vec<super::Property>> {
    let owner = tag.map_or(style, |tag| spans.partition_point(|s| s.start < tag.start));
    let mut out = keys.to_vec();
    let mut declarations: Vec<super::Property> = Vec::new();
    for (key, value) in &mut out {
        *key = match name(xml, spans, owner, key)? {
            Some(k) => k,
            None => {
                let (qualified, declare) = binding(xml, spans, owner, key)?;
                if value.is_some()
                    && let Some(uri) = declare
                    && let Some((prefix, _)) = qualified.split_once(':')
                {
                    let name = format!("xmlns:{prefix}");
                    if !declarations.iter().any(|(k, _)| *k == name) {
                        declarations.push((name, Some(uri.to_owned())));
                    }
                }
                qualified
            },
        };
    }
    out.extend(declarations);
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sibling_frames_resolve_their_own_declarations() -> Result<()> {
        let xml = format!(
            r#"<draw:g xmlns:draw="{DRAW}" xmlns:svg="{SVG}">
            <draw:frame svg:width="1cm"/>
            <draw:frame xmlns:svg="urn:other" xmlns:v="{SVG}" svg:width="ignored" v:width="2cm"/>
            <draw:frame svg:width="3cm"/>
        </draw:g>"#
        );
        let spans = crate::advanced::scan(&xml)?;
        let mut scope = Scope::default();
        for i in 1..=3 {
            let fields = scope.attributes(&xml, &spans, i)?;
            let expected = format!("{i}cm");
            assert!(
                fields
                    .iter()
                    .any(|(k, v)| k == "svg:width" && v == &expected)
            );
        }
        Ok(())
    }
}

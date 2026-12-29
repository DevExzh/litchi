//! Edit only the known direct children of an ODP annotation.
use super::{DC, Info, LOEXT, META, Record, Result, SVG, TEXT, invalid_error};
use crate::attributes::Bindings;
use crate::scene::Fragment;
use litchi_odf_common::{
    XmlStreamLimits,
    annotation::{Annotation, Element},
};
use std::ops::Range;

// Direct annotation children. An extension may use the same local name.
const AUTHOR: usize = 0;
const DATE: usize = 1;
const INITIALS: usize = 2;
const BODY: usize = 3;

fn field(annotation: &Annotation, child: &Element) -> Option<usize> {
    let (prefix, local) = child.name().split_once(':').unwrap_or(("", child.name()));
    let declaration = if prefix.is_empty() {
        "xmlns".to_owned()
    } else {
        format!("xmlns:{prefix}")
    };
    let uri = child
        .attribute(&declaration)
        .or_else(|| annotation.namespaces().get(prefix).map(String::as_str))?;
    match (uri, local) {
        (DC, "creator") => Some(AUTHOR),
        (DC, "date") => Some(DATE),
        (META, "creator-initials") | (LOEXT | TEXT, "sender-initials") => Some(INITIALS),
        (TEXT, "p" | "h" | "list") => Some(BODY),
        _ => None,
    }
}

fn formatted<'a>(el: &'a Element, scope: &mut Bindings<'a>) -> bool {
    use litchi_odf_common::annotation::Node;
    let mark = scope.0.len();
    for (key, uri) in el.attributes() {
        if let Some(prefix) = key.strip_prefix("xmlns:") {
            scope.0.push((prefix, uri));
        } else if key == "xmlns" {
            scope.0.push(("", uri));
        }
    }
    let (prefix, local) = el.name().split_once(':').unwrap_or(("", el.name()));
    let rich = scope.uri(prefix) == Some(TEXT)
        && (matches!(local, "list" | "h" | "a")
            || el.attributes().keys().any(|key| {
                scope.matches(key, TEXT, "style-name") || scope.matches(key, TEXT, "class-names")
            }))
        || el
            .children()
            .iter()
            .any(|n| matches!(n, Node::Element(e) if formatted(e,scope)));
    scope.0.truncate(mark);
    rich
}

impl Info {
    /// Resolved state, reply parent and rich text that plain slide
    /// comment insertion cannot carry.
    #[must_use]
    pub fn review_details(&self) -> [bool; 3] {
        let resolved = self
            .attribute(LOEXT, "resolved")
            .is_some_and(|s| !matches!(s, "false" | "0"));
        let reply = ["parent-name", "parent-id"]
            .iter()
            .any(|key| self.attribute(LOEXT, key).is_some_and(|s| !s.is_empty()));
        let mut scope = Bindings::from_map(self.annotation.namespaces());
        let rich = self
            .annotation
            .children()
            .iter()
            .any(|el| field(&self.annotation, el) == Some(BODY) && formatted(el, &mut scope));
        [resolved, reply, rich]
    }

    /// Plain paragraphs of this comment, excluding application-specific children.
    #[must_use]
    pub fn body_text(&self) -> String {
        let a = &self.annotation;
        let mut out = String::new();
        let mut first = true;
        for child in a.children() {
            if field(a, child) == Some(BODY) {
                if !first {
                    out.push('\n');
                }
                first = false;
                out.push_str(&child.plain_text());
            }
        }
        out
    }

    fn metadata(&self, kind: usize) -> Option<String> {
        let a = &self.annotation;
        a.children()
            .iter()
            .find(|child| field(a, child) == Some(kind))
            .map(Element::plain_text)
    }
    fn attribute(&self, uri: &str, local: &str) -> Option<&str> {
        let scope = Bindings::from_map(self.annotation.namespaces());
        self.annotation
            .attributes()
            .iter()
            .find_map(|(k, v)| scope.matches(k, uri, local).then_some(v.as_str()))
    }

    /// Author recorded in Dublin Core metadata or the ODF author attribute.
    #[must_use]
    pub fn author(&self) -> Option<String> {
        self.metadata(AUTHOR)
            .or_else(|| self.attribute(super::OFFICE, "author").map(str::to_owned))
    }
    /// Creation date recorded in Dublin Core metadata or the ODF creation date attribute.
    #[must_use]
    pub fn date(&self) -> Option<String> {
        self.metadata(DATE).or_else(|| {
            self.attribute(super::OFFICE, "create-date")
                .map(str::to_owned)
        })
    }
    /// The value of a drawing coordinate in the ODF SVG-compatible namespace.
    #[must_use]
    pub fn coordinate(&self, name: &str) -> Option<&str> {
        self.attribute(SVG, name)
    }
    /// Author initials in ODF or Impress metadata.
    #[must_use]
    pub fn initials(&self) -> Option<String> {
        self.metadata(INITIALS)
    }
}

impl Record {
    pub(super) fn patch(
        &self,
        xml: &str,
        fields: &Annotation,
        limits: &XmlStreamLimits,
    ) -> Result<Vec<(Range<usize>, Fragment)>> {
        let mut edits = Vec::new();
        let mut replacement: [String; 4] = Default::default();
        let mut paragraphs = Vec::new();
        for child in fields.children() {
            let (i, prefix, uri) = match child.name() {
                "dc:creator" => (AUTHOR, "dc", DC),
                "dc:date" => (DATE, "dc", DC),
                "meta:creator-initials" => (INITIALS, "meta", META),
                "text:p" => (BODY, "text", TEXT),
                _ => return Err(invalid_error("invalid ODP comment field")),
            };
            let out = &mut replacement[i];
            let pos = out.len() + 1 + child.name().len();
            child.write_xml(out, limits)?;
            out.insert_str(pos, &format!(r#" xmlns:{prefix}="{uri}""#));
            if i == BODY && self.span.close_start.is_some() {
                paragraphs.push(std::mem::take(out));
            }
        }
        let mut at = [self.span.close_start.unwrap_or(self.open_end); 4];
        let body_changed = !paragraphs.is_empty();
        let mut paragraphs = paragraphs.into_iter();
        // Reuse one slot per paragraph. A thread between two paragraphs
        // must stay between them after a multiline text replacement.
        for (child, range) in self.annotation.children().iter().zip(&self.children) {
            if let Some(i) = field(&self.annotation, child) {
                for pos in &mut at[..=i] {
                    *pos = (*pos).min(range.start);
                }
                if i == BODY && body_changed {
                    edits.push((
                        range.clone(),
                        paragraphs.next().map_or(Fragment::Delete, Fragment::Markup),
                    ));
                    at[BODY] = range.end;
                } else if !replacement[i].is_empty() {
                    edits.push((range.clone(), Fragment::Delete));
                }
            }
        }
        replacement[BODY].extend(paragraphs);
        let start = self.span.start..self.open_end;
        if self.span.close_start.is_none() || !fields.attributes().is_empty() {
            let raw = &xml[start.clone()];
            let mut open = raw.to_owned();
            for (key, value) in fields.attributes() {
                let local = key.split_once(':').map_or(key.as_str(), |(_, local)| local);
                let mut scope = Bindings::from_map(self.annotation.namespaces());
                let current = open.clone();
                scope.enter(&current);
                scope.set(&mut open, SVG, "svg", local, Some(value));
            }
            if self.span.close_start.is_none() && replacement.iter().any(|s| !s.is_empty()) {
                // Only the slash disappears when a source tag gains children.
                open.remove(open.len() - 2);
                for child in &replacement {
                    open.push_str(child);
                }
                open.push_str(&format!("</{}>", self.span.qname));
                edits.push((start, Fragment::Markup(open)));
                return Ok(edits);
            }
            if open != raw {
                // Only the escaped attribute text changed. Retain the producer's
                // spacing and quoting, including on an empty annotation.
                let from = 1 + self.span.qname.len();
                let suffix = if raw.ends_with("/>") { 2 } else { 1 };
                edits.push((
                    start.start + from..start.end - suffix,
                    Fragment::Text(open[from..open.len() - suffix].to_owned()),
                ));
            }
        }
        for (i, body) in replacement.into_iter().enumerate() {
            if !body.is_empty() {
                edits.push((at[i]..at[i], Fragment::Markup(body)));
            }
        }
        Ok(edits)
    }
}

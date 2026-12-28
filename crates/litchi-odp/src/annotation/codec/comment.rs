//! Read standard comment fields by expanded name.
use super::{DC, Info, LOEXT, META, TEXT};
use crate::attributes::Bindings;
use litchi_odf_common::annotation::{Annotation, Element};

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

impl Info {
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
    /// Author initials in ODF or Impress metadata.
    #[must_use]
    pub fn initials(&self) -> Option<String> {
        self.metadata(INITIALS)
    }
}

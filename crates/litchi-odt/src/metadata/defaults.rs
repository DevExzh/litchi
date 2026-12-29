//! The paragraph family default supplies both paragraph and character values.
//! Named styles and automatic styles can override each value independently.
use crate::body::xml::{self, Ns, Prefixes};
use crate::body::{ParagraphProperties, TextProperties};

/// Opening tags captured during the existing styles registry pass.
#[derive(Default)]
pub(crate) struct Index {
    pub(crate) declarations: Option<usize>,
    pub(crate) common: usize,
    simple_end: usize,
    in_common: bool,
    style: usize,
    paragraph: usize,
    text: usize,
    inside: bool,
    invalid: bool,
    notes: Vec<usize>,
}

impl Index {
    #[inline]
    pub(crate) fn record(&mut self, depth: usize, local: &[u8], at: usize, xml: &str) {
        if depth == 1 {
            self.in_common = local == b"styles";
            if local == b"font-face-decls" {
                self.declarations = Some(at);
                self.simple_end = 0;
            }
            if self.in_common {
                self.invalid |= self.common != 0;
                self.common = at;
            }
            self.inside = false;
        } else if depth == 2 {
            if self.in_common && local == b"notes-configuration" {
                self.notes.push(at);
            }
            self.inside = self.in_common
                && local == b"default-style"
                && opening(xml, at).is_some_and(|tag| {
                    xml::attributes(tag)
                        .any(|(k, v)| k.ends_with(":family") && xml::unescape(v) == "paragraph")
                });
            if self.inside {
                self.invalid |= self.style != 0;
                self.style = at;
            }
        } else if depth == 3 && self.inside {
            let slot = match local {
                b"paragraph-properties" => &mut self.paragraph,
                b"text-properties" => &mut self.text,
                _ => return,
            };
            self.invalid |= std::mem::replace(slot, at) != 0;
        }
    }

    pub(crate) fn catalog<'a>(&self, xml: &'a str) -> &'a str {
        self.declarations
            .and_then(|at| opening(xml, at))
            .unwrap_or_default()
    }

    #[inline]
    pub(crate) fn end_simple_faces(&mut self, at: usize) {
        if self.simple_end == 0 && self.declarations.is_some() {
            self.simple_end = at;
        }
    }

    /// Visit direct font faces only until the caller has found its references.
    pub(crate) fn visit_faces(&self, xml: &str, visit: &mut dyn FnMut(&str) -> bool) {
        use quick_xml::{Reader, events::Event};
        let Some(at) = self.declarations else { return };
        let mut reader = Reader::from_str(&xml[at..]);
        let Ok(Event::Start(_)) = reader.read_event() else {
            return;
        };
        loop {
            let start = at + reader.buffer_position() as usize;
            let Ok(event) = reader.read_event() else {
                return;
            };
            match &event {
                Event::Start(tag) | Event::Empty(tag) => {
                    if tag.local_name().as_ref() == b"font-face"
                        && !visit(&xml[start..at + reader.buffer_position() as usize])
                    {
                        return;
                    }
                    if matches!(event, Event::Start(_)) && reader.read_to_end(tag.name()).is_err() {
                        return;
                    }
                },
                Event::Eof | Event::End(_) => return,
                _ => {},
            }
        }
    }

    #[inline]
    pub(crate) fn needs_tag(&self, depth: usize) -> bool {
        depth == 1 || depth == 2 && self.in_common || depth == 3 && self.inside
    }

    pub(crate) fn resolve<'a>(&self, xml: &'a str, root: &'a str) -> Option<Defaults<'a>> {
        if self.invalid {
            return None;
        }
        if self.common == 0 {
            return Some(Defaults {
                root,
                ..Defaults::default()
            });
        }
        let common = opening(xml, self.common)?;
        let mut p = Prefixes::page(root)?;
        p.style_bindings(common)?;
        if !p.element(common, Ns::Office, "styles") {
            return None;
        }
        let notes = super::notes::Notes::read(xml, &self.notes, &p);
        if self.style == 0 {
            return Some(Defaults {
                root,
                notes,
                prefixes: Some(p),
                ..Defaults::default()
            });
        }
        let style = opening(xml, self.style)?;
        p.style_bindings(style)?;
        if !p.element(style, Ns::Style, "default-style")
            || xml::attribute(style, &p, Ns::Style, "family").as_deref() != Some("paragraph")
        {
            return None;
        }
        let child = |at, name| {
            let tag = if at == 0 { "" } else { opening(xml, at)? };
            let scope = p.scoped(tag)?;
            (at == 0 || scope.element(tag, Ns::Style, name)).then_some((tag, scope))
        };
        let (paragraph, para) = child(self.paragraph, "paragraph-properties")?;
        let (text, chars) = child(self.text, "text-properties")?;
        let attr = |ns, name| xml::attribute(paragraph, &para, ns, name);
        let mut properties = TextProperties::read(text, &chars);
        let mut resolved = properties.resolved_faces();
        if resolved != [true; 3] {
            let catalog = self.catalog(xml);
            let bindings = xml::Bindings::new(root, catalog);
            let mut candidates = [None; 3];
            if !catalog.ends_with("/>")
                && let Some(at) = self.declarations
                && let Some(faces) = xml.get(at + catalog.len()..self.simple_end)
            {
                for (slot, id) in candidates.iter_mut().zip(properties.face_references()) {
                    if let Some(id) = id {
                        *slot = candidate(faces, id, &bindings);
                    }
                }
            }
            let mut visit = |face: &str| {
                #[cfg(test)]
                VISITS.set(VISITS.get() + 1);
                properties.resolve_default_face(face, &bindings, &mut resolved);
                resolved != [true; 3]
            };
            if candidates.into_iter().flatten().all(&mut visit) {
                self.visit_faces(xml, &mut visit);
            }
        }
        Some(Defaults {
            root,
            tags: [style, paragraph, text],
            notes,
            tab_stop: attr(Ns::Style, "tab-stop-distance").and_then(|s| s.parse().ok()),
            hyphenate: match xml::attribute(text, &chars, Ns::Fo, "hyphenate").as_deref() {
                Some("true" | "1") => Some(true),
                Some("false" | "0") => Some(false),
                _ => None,
            },
            strict: match attr(Ns::Style, "line-break").as_deref() {
                Some("strict") => Some(true),
                Some("normal") => Some(false),
                _ => None,
            },
            hanging: match attr(Ns::Style, "punctuation-wrap").as_deref() {
                Some("hanging") => Some(true),
                Some("simple") => Some(false),
                _ => None,
            },
            paragraph: ParagraphProperties::read(paragraph, &para),
            text: properties,
            rtl: match attr(Ns::Style, "writing-mode").as_deref() {
                Some("rl" | "rl-tb") => Some(true),
                Some("lr" | "lr-tb") => Some(false),
                _ => None,
            },
            alignment: attr(Ns::Fo, "text-align").and_then(|v| v.parse().ok()),
            automatic: matches!(
                attr(Ns::Style, "writing-mode-automatic").as_deref(),
                Some("true" | "1")
            ),
            relative: attr(Ns::Style, "line-spacing").is_some()
                || attr(Ns::Style, "line-height-at-least").is_some(),
            prefixes: Some(p),
        })
    }
}

/// The first literal occurrence in a run of empty elements can identify
/// a direct face. Earlier entity references can hide a match, so defer to
/// the XML visitor when the prefix is ambiguous.
#[inline(never)]
fn candidate<'a>(faces: &'a str, id: &str, bindings: &xml::Bindings) -> Option<&'a str> {
    let bytes = faces.as_bytes();
    let at = memchr::memmem::find(bytes, id.as_bytes())?;
    if memchr::memchr(b'&', &bytes[..at]).is_some() {
        return None;
    }
    let start = memchr::memrchr(b'<', &bytes[..at])?;
    let tag = opening(faces, start)?;
    (bindings.face(tag).face_name().as_deref() == Some(id)).then_some(tag)
}

#[inline(never)]
pub(super) fn opening(xml: &str, at: usize) -> Option<&str> {
    xml.get(at..xml::tag_end(xml.as_bytes(), at)?)
}

/// Explicit defaults of the paragraph family in the common styles.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct Defaults<'a> {
    pub(crate) notes: super::notes::Notes<'a>,
    /// Distance between default tab stops.
    pub tab_stop: Option<litchi_odf_common::value::Length>,
    /// Automatic word hyphenation.
    pub hyphenate: Option<bool>,
    /// Apply strict line breaking rules.
    pub strict: Option<bool>,
    /// Allow punctuation to hang beyond the end of a line.
    pub hanging: Option<bool>,
    pub(crate) prefixes: Option<Prefixes>,
    pub(crate) root: &'a str,
    pub(crate) tags: [&'a str; 3],
    /// Character declarations, independent of named styles.
    pub text: TextProperties<'a>,
    /// Paragraph declarations, independent of named styles.
    pub paragraph: ParagraphProperties<'a>,
    /// Horizontal writing direction.
    pub rtl: Option<bool>,
    /// Alignment before resolving the start and end edges.
    pub alignment: Option<litchi_odf_common::value::TextAlign>,
    /// Whether automatic direction can override the writing mode.
    pub automatic: bool,
    /// Whether another line spacing declaration can override the line height.
    pub relative: bool,
}

impl Defaults<'_> {
    /// Whether footnotes explicitly restart within the document.
    #[must_use]
    pub fn footnotes_restart(&self) -> bool {
        self.notes.restarts
    }

    /// Numbering for footnotes and endnotes, in that order. An ambiguous
    /// declaration has no usable value.
    #[must_use]
    pub fn note_numbering(&self, index: usize) -> Option<super::NoteNumbering> {
        (!*self.notes.ambiguous.get(index)?).then_some(self.notes.values[index])
    }
}

/// Assignments to the default paragraph style.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct DefaultsUpdate {
    /// Numbering changes for footnotes and endnotes, in that order.
    pub notes: [super::NoteNumbering; 2],
    pub(crate) slots: Vec<(Ns, &'static str, String)>,
    /// Distance between default tab stops.
    pub tab_stop: Option<litchi_odf_common::value::Length>,
    /// Automatic word hyphenation.
    pub hyphenate: Option<bool>,
    /// Apply strict line breaking rules.
    pub strict: Option<bool>,
    /// Allow punctuation to hang beyond the end of a line.
    pub hanging: Option<bool>,
    /// Character properties.
    pub text: crate::body::TextPropertyUpdate,
    /// Paragraph properties.
    pub paragraph: crate::body::ParagraphPropertyUpdate,
    /// Horizontal writing direction.
    pub rtl: Option<bool>,
}

// An empty position means the source has no declaration for this script.
static SLOTS: [[&str; 3]; 3] = [
    ["font-size", "font-size-asian", "font-size-complex"],
    ["font-weight", "font-weight-asian", "font-weight-complex"],
    ["font-style", "font-style-asian", "font-style-complex"],
];

impl DefaultsUpdate {
    /// Check one script slot without accepting arbitrary XML values.
    #[doc(hidden)]
    pub fn valid_slot(group: usize, s: &str) -> bool {
        if s.is_empty() {
            return true;
        }
        if s.len() > 64 {
            return false;
        }
        match group {
            0 => {
                use litchi_odf_common::value::LengthOrPercent;
                match s.parse() {
                    Ok(LengthOrPercent::Length(v)) => v.value() > 0.,
                    Ok(LengthOrPercent::Percent(v)) => v.value() > 0.,
                    _ => false,
                }
            },
            1 => {
                matches!(s, "bold" | "normal") || matches!(s.as_bytes(), [b'1'..=b'9', b'0', b'0'])
            },
            2 => matches!(s, "italic" | "normal" | "oblique"),
            _ => false,
        }
    }

    /// Stage one independently declared group from a v2 dump.
    #[doc(hidden)]
    pub fn replay_slots(&mut self, group: usize, slots: &[String]) -> bool {
        let Some(keys) = SLOTS.get(group) else {
            return false;
        };
        if slots.len() != 3
            || slots.iter().all(String::is_empty)
            || !slots.iter().all(|s| Self::valid_slot(group, s))
        {
            return false;
        }
        for (i, v) in slots.iter().enumerate() {
            if !v.is_empty() {
                self.slots
                    .push((if i == 0 { Ns::Fo } else { Ns::Style }, keys[i], v.clone()));
            }
        }
        true
    }

    /// Whether the update includes script declarations from a v2 dump.
    #[doc(hidden)]
    pub fn has_slots(&self) -> bool {
        !self.slots.is_empty()
    }
}

impl crate::Package {
    /// Supply an empty styles part before editing a package without styles.
    ///
    /// # Errors
    /// Returns an error for signed, encrypted or uncopyable packages.
    pub fn with_style_container(&self) -> Result<Option<Self>, super::Error> {
        use litchi_odf_common::package::edit::{Addition, rebuild_package};
        let doc = self.document()?;
        if doc.transaction_styles_xml().is_some() {
            return Ok(None);
        }
        if self.envelope_kind()? != crate::transaction::EnvelopeKind::Plain {
            return Err(litchi_core::Error::Unsupported(
                "cannot add styles to a signed or encrypted ODT".into(),
            )
            .into());
        }
        let part = Addition {
            path: "styles.xml".into(),
            bytes: crate::core::Structure::default_styles_xml().into_bytes(),
            media_type: "text/xml".into(),
        };
        let bytes = rebuild_package(
            doc.transaction_package(),
            doc.transaction_content_xml(),
            vec![part],
            Vec::new(),
            [],
            [],
        )?;
        Self::from_bytes(&bytes).map(Some)
    }
}

impl super::Edit {
    /// Stage explicit declarations on the default paragraph style.
    ///
    /// # Errors
    /// Returns an error for ambiguous styles or invalid values.
    pub fn set_defaults(&mut self, update: &DefaultsUpdate) -> Result<(), super::Error> {
        self.inner.set_defaults(update)?;
        self.fields += 1;
        Ok(())
    }
}

#[cfg(test)]
std::thread_local!(static VISITS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) });

#[cfg(test)]
#[test]
fn resolves_only_referenced_faces_and_stops_at_identity_matches() {
    for (attrs, count) in [
        ("", 0),
        (r#"fo:font-family="Western""#, 0),
        (r#"style:font-name="First""#, 1),
        (
            r#"style:font-name="First" style:font-name-asian="Second" style:font-name-complex="First""#,
            2,
        ),
    ] {
        let xml = format!(
            r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
            <office:font-face-decls>
            <style:font-face style:name="First" svg:font-family="First"/>
            <style:font-face style:name="Second" svg:font-family="Asian"/>
            <style:font-face style:name="Other" svg:font-family="Other"/>
            </office:font-face-decls>
            <office:styles><style:default-style style:family="paragraph"><style:text-properties {attrs}/></style:default-style></office:styles></office:document-styles>"#
        );
        let mut index = crate::page_layout::geometry::Index::default();
        crate::elements::style::StyleRegistry::read(&xml, &mut index).unwrap();
        VISITS.set(0);
        let defaults = index.defaults(Some(&xml)).unwrap();
        assert_eq!(VISITS.get(), count, "{attrs}");
        if count == 2 {
            assert_eq!(defaults.text.script_fonts(), [Some("Asian"), Some("First")]);
        }
    }
}

#[cfg(test)]
#[test]
fn read_catalog_bindings_once_for_the_last_face() {
    use std::fmt::Write;
    for count in [2000, 4000, 8000] {
        let mut catalog = String::from("<office:font-face-decls");
        for i in 0..count / 16 {
            write!(catalog, r#" xmlns:z{i}="urn:example:{i}""#).unwrap();
        }
        catalog.push_str(r#" xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">"#);
        catalog.push_str("<!-- catalog -->");
        for i in 1..=count {
            write!(
                catalog,
                r#"<style:font-face style:name="F{i}" v:font-family="Family {i}"/>"#
            )
            .unwrap();
        }
        let xml = format!(
            r#"<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0">{catalog}</office:font-face-decls><office:styles><style:default-style style:family="paragraph"><style:text-properties style:font-name="F{count}"/></style:default-style></office:styles></office:document-styles>"#
        );
        let mut index = crate::page_layout::geometry::Index::default();
        crate::elements::style::StyleRegistry::read(&xml, &mut index).unwrap();
        VISITS.set(0);
        xml::CATALOG_READS.set(0);
        let d = index.defaults(Some(&xml)).unwrap();
        assert_eq!(d.text.font().unwrap(), format!("Family {count}"));
        assert_eq!(xml::CATALOG_READS.get(), 1);
        assert_eq!(VISITS.get(), 1);
    }
}

#[cfg(test)]
#[test]
fn face_candidates_respect_xml_structure_and_escaped_identifiers() {
    let decoy = r#"<s:font-face s:name="Western" v:font-family="Wrong"/>"#;
    for (prefix, id) in [
        (format!("<!--{decoy}-->"), "Western"),
        (format!("<s:other>{decoy}</s:other>"), "Western"),
        (format!("<![CDATA[{decoy}]]>"), "Western"),
        (
            String::from(r#"<s:font-face s:name="Other" v:font-family="Western"/>"#),
            "Western",
        ),
        (String::new(), "West&#101;rn"),
    ] {
        let xml = format!(
            r#"<o:document-styles xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"><o:font-face-decls>{prefix}<s:font-face s:name="{id}" v:font-family="Courier"/>{decoy}</o:font-face-decls><o:styles><s:default-style s:family="paragraph"><s:text-properties s:font-name="Western"/></s:default-style></o:styles></o:document-styles>"#
        );
        let mut index = crate::page_layout::geometry::Index::default();
        crate::elements::style::StyleRegistry::read(&xml, &mut index).unwrap();
        assert_eq!(
            index.defaults(Some(&xml)).unwrap().text.font(),
            Some("Courier"),
            "{prefix}"
        );
    }
}

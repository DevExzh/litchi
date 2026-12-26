//! The paragraph family default supplies both paragraph and character values.
//! Named styles and automatic styles can override each value independently.
use crate::body::xml::{self, Ns, Prefixes};
use crate::body::{ParagraphProperties, TextProperties};

/// Opening tags captured during the existing styles registry pass.
#[derive(Default)]
pub(crate) struct Index {
    pub(crate) faces: Vec<u32>,
    pub(crate) declarations: Option<usize>,
    in_faces: bool,
    pub(crate) common: usize,
    in_common: bool,
    style: usize,
    paragraph: usize,
    text: usize,
    inside: bool,
    invalid: bool,
}

impl Index {
    #[inline]
    pub(crate) fn record(&mut self, depth: usize, local: &[u8], at: usize, xml: &str) {
        if depth == 1 {
            self.in_common = local == b"styles";
            self.in_faces = local == b"font-face-decls";
            if self.in_faces {
                self.declarations = Some(at);
            }
            if self.in_common {
                self.invalid |= self.common != 0;
                self.common = at;
            }
            self.inside = false;
        } else if depth == 2 {
            if self.in_faces
                && local == b"font-face"
                && let Ok(offset) = u32::try_from(at)
            {
                self.faces.push(offset);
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

    pub(crate) fn resolve<'a>(&self, xml: &'a str, root: &str) -> Option<Defaults<'a>> {
        if self.invalid {
            return None;
        }
        if self.common == 0 {
            return Some(Defaults::default());
        }
        let common = opening(xml, self.common)?;
        let mut p = Prefixes::page(root)?;
        if !p.is(xml::tag_name(common).as_bytes(), Ns::Office, "styles") {
            return None;
        }
        p.style_bindings(common)?;
        if self.style == 0 {
            return Some(Defaults {
                prefixes: Some(p),
                ..Defaults::default()
            });
        }
        p.style_bindings(opening(xml, self.style)?)?;
        let tag = |at, name| {
            let tag = opening(xml, at)?;
            p.is(xml::tag_name(tag).as_bytes(), Ns::Style, name)
                .then_some(tag)
        };
        let style = tag(self.style, "default-style")?;
        if !xml::attributes(style).any(|(k, v)| {
            p.is(k.as_bytes(), Ns::Style, "family") && xml::unescape(v) == "paragraph"
        }) {
            return None;
        }
        let paragraph = if self.paragraph == 0 {
            ""
        } else {
            tag(self.paragraph, "paragraph-properties")?
        };
        let text = if self.text == 0 {
            ""
        } else {
            tag(self.text, "text-properties")?
        };
        if paragraph.contains("xmlns:") || text.contains("xmlns:") {
            return None;
        }
        let attr = |ns, name| {
            xml::attributes(paragraph)
                .find_map(|(k, v)| p.is(k.as_bytes(), ns, name).then(|| xml::unescape(v)))
        };
        let mut properties = TextProperties::read(text, &p);
        if p.is_bound(Ns::Svg) {
            let mut resolved = [false; 3];
            for &at in &self.faces {
                let Some(face) = opening(xml, at as usize) else {
                    continue;
                };
                if !p.is(xml::tag_name(face).as_bytes(), Ns::Style, "font-face") {
                    continue;
                }
                properties.resolve_default_face(face, &p, &mut resolved);
            }
        }
        Some(Defaults {
            tags: [style, paragraph, text],
            tab_stop: attr(Ns::Style, "tab-stop-distance").and_then(|s| s.parse().ok()),
            hyphenate: xml::attributes(text).find_map(|(k, v)| {
                if !p.is(k.as_bytes(), Ns::Fo, "hyphenate") {
                    return None;
                }
                match xml::unescape(v).as_ref() {
                    "true" | "1" => Some(true),
                    "false" | "0" => Some(false),
                    _ => None,
                }
            }),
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
            paragraph: ParagraphProperties::read(paragraph, &p),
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

fn opening(xml: &str, at: usize) -> Option<&str> {
    xml.get(at..xml::tag_end(xml.as_bytes(), at)?)
}

/// Explicit defaults of the paragraph family in the common styles.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct Defaults<'a> {
    /// Distance between default tab stops.
    pub tab_stop: Option<litchi_odf_common::value::Length>,
    /// Automatic word hyphenation.
    pub hyphenate: Option<bool>,
    /// Apply strict line breaking rules.
    pub strict: Option<bool>,
    /// Allow punctuation to hang beyond the end of a line.
    pub hanging: Option<bool>,
    pub(crate) prefixes: Option<Prefixes>,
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

/// Assignments to the default paragraph style.
#[derive(Default, Debug)]
#[non_exhaustive]
pub struct DefaultsUpdate {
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

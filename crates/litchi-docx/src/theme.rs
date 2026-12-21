#![expect(
    clippy::arbitrary_source_item_ordering,
    reason = "items remain grouped by OOXML schema family and package lifecycle"
)]
use crate::error::{Error, Result};
use litchi_drawingml::theme::Palette;
/// Theme support for Word documents.
///
/// Themes define the color scheme, fonts, and effects used in a document.
use litchi_ooxml_common::xml::{is_drawingml_name, unqualified_attribute_value};
use litchi_opc::part::Part;
use quick_xml::encoding::Decoder;
use quick_xml::events::BytesStart;
use quick_xml::events::Event;
use quick_xml::name::ResolveResult;
use quick_xml::reader::NsReader;

/// Document theme containing color scheme, font scheme, and format scheme.
///
/// # Examples
///
/// ```rust,no_run
/// use litchi_docx::Package;
///
/// let pkg = Package::open("document.docx")?;
/// let doc = pkg.document()?;
///
/// if let Some(theme) = doc.theme()? {
///     if let Some(name) = theme.name() {
///         println!("Theme: {}", name);
///     }
/// }
/// # Ok::<(), Box<dyn std::error::Error>>(())
/// ```
#[derive(Debug, Clone)]
pub struct Theme {
    /// Theme name
    name: Option<String>,
    /// Major font (for headings)
    major_font: Option<String>,
    /// Minor font (for body text)
    minor_font: Option<String>,
    /// Color scheme name
    color_scheme: Option<String>,
}

impl Theme {
    /// Create a new empty Theme.
    #[must_use]
    pub fn new() -> Self {
        Self {
            name: None,
            major_font: None,
            minor_font: None,
            color_scheme: None,
        }
    }

    /// Get the theme name.
    #[inline]
    #[must_use]
    pub fn name(&self) -> Option<&str> {
        self.name.as_deref()
    }

    /// Get the major font (for headings).
    #[inline]
    #[must_use]
    pub fn major_font(&self) -> Option<&str> {
        self.major_font.as_deref()
    }

    /// Get the minor font (for body text).
    #[inline]
    #[must_use]
    pub fn minor_font(&self) -> Option<&str> {
        self.minor_font.as_deref()
    }

    /// Get the color scheme name.
    #[inline]
    #[must_use]
    pub fn color_scheme(&self) -> Option<&str> {
        self.color_scheme.as_deref()
    }

    /// Extract theme from a theme part.
    pub(crate) fn extract_from_part(part: &dyn Part) -> Result<Self> {
        let xml_bytes = litchi_ooxml_common::mce::process_part(part)?;
        let mut reader = NsReader::from_reader(xml_bytes.as_ref());

        let mut theme = Self::new();
        let mut in_major_font = false;
        let mut in_minor_font = false;
        let mut depth = 0usize;

        loop {
            let decoder = reader.decoder();
            let (namespace, event) = reader
                .read_resolved_event()
                .map_err(|error| Error::Xml(error.to_string()))?;
            match event {
                Event::Start(element) => {
                    depth = depth.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("DrawingML nesting is too deep".to_string())
                    })?;
                    parse_theme_element(
                        &mut theme,
                        &namespace,
                        &element,
                        decoder,
                        in_major_font,
                        in_minor_font,
                    )?;
                    if is_drawingml_name(&namespace, element.name(), b"majorFont") {
                        in_major_font = true;
                    } else if is_drawingml_name(&namespace, element.name(), b"minorFont") {
                        in_minor_font = true;
                    }
                },
                Event::Empty(element) => parse_theme_element(
                    &mut theme,
                    &namespace,
                    &element,
                    decoder,
                    in_major_font,
                    in_minor_font,
                )?,
                Event::End(element) => {
                    if is_drawingml_name(&namespace, element.name(), b"majorFont") {
                        in_major_font = false;
                    } else if is_drawingml_name(&namespace, element.name(), b"minorFont") {
                        in_minor_font = false;
                    }
                    depth = depth.checked_sub(1).ok_or_else(|| {
                        Error::InvalidFormat("invalid DrawingML nesting".to_string())
                    })?;
                },
                Event::Eof if depth != 0 => {
                    return Err(Error::InvalidFormat(
                        "unterminated DrawingML theme XML".to_string(),
                    ));
                },
                Event::Eof => break,
                Event::Text(_)
                | Event::CData(_)
                | Event::Comment(_)
                | Event::Decl(_)
                | Event::PI(_)
                | Event::DocType(_)
                | Event::GeneralRef(_) => {},
            }
        }

        Ok(theme)
    }
}

fn parse_theme_element(
    theme: &mut Theme,
    namespace: &ResolveResult<'_>,
    element: &BytesStart<'_>,
    decoder: Decoder,
    in_major_font: bool,
    in_minor_font: bool,
) -> Result<()> {
    if is_drawingml_name(namespace, element.name(), b"theme") {
        theme.name = unqualified_attribute_value(element, b"name", decoder)?;
    } else if is_drawingml_name(namespace, element.name(), b"clrScheme") {
        theme.color_scheme = unqualified_attribute_value(element, b"name", decoder)?;
    } else if is_drawingml_name(namespace, element.name(), b"latin")
        && let Some(font) = unqualified_attribute_value(element, b"typeface", decoder)?
    {
        if in_major_font && theme.major_font.is_none() {
            theme.major_font = Some(font);
        } else if in_minor_font && theme.minor_font.is_none() {
            theme.minor_font = Some(font);
        }
    }
    Ok(())
}

impl Default for Theme {
    fn default() -> Self {
        Self::new()
    }
}

// ECMA-376 Part 1 §20.1.6. Follow the main document's Theme relationship,
// including Strict packages and producers using a different part name.
// Relationship iteration is unordered. For duplicate links, read and
// update the valid internal target with the lexicographically first ID.
pub(crate) fn target(
    rels: &litchi_opc::Relationships,
    is_theme: impl Fn(&litchi_opc::PackURI) -> Result<bool>,
) -> Result<Option<litchi_opc::PackURI>> {
    use litchi_opc::constants::relationship_type::THEME;
    const STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/theme";
    let mut selected = None;
    for rel in rels
        .iter()
        .filter(|r| !r.is_external() && matches!(r.reltype(), THEME | STRICT))
    {
        let uri = rel.target_partname()?;
        match is_theme(&uri) {
            Ok(true) => {
                if selected.as_ref().is_none_or(|(id, _)| rel.r_id() < *id) {
                    selected = Some((rel.r_id(), uri));
                }
            },
            Ok(false) | Err(Error::Opc(litchi_opc::OpcError::PartNotFound(_))) => {},
            Err(error) => return Err(error),
        }
    }
    Ok(selected.map(|(_, uri)| uri))
}

pub(crate) fn theme_target(opc: &litchi_opc::OpcPackage) -> Result<Option<litchi_opc::PackURI>> {
    target(opc.main_document_part()?.rels(), |uri| {
        Ok(opc
            .get_part(uri)?
            .content_type()
            .eq_ignore_ascii_case(litchi_opc::constants::content_type::OFC_THEME))
    })
}

pub(crate) fn updated_schemes(
    source: &[u8],
    colors: &Palette,
    fonts: &litchi_drawingml::theme::FontSet,
) -> Result<Option<Vec<u8>>> {
    use litchi_drawingml::theme::codec::{self, Limits};
    let limits = Limits::DEFAULT;
    let current = codec::read_with_format_scheme(source, limits)?.0;
    let mut updated = None;
    if current.colors != *colors {
        updated = Some(codec::replace_rgb_slots(source, colors, limits)?);
    }
    if current.fonts != *fonts {
        updated = Some(codec::replace_typefaces(
            updated.as_deref().unwrap_or(source),
            fonts,
            limits,
        )?);
    }
    Ok(updated)
}

impl crate::Package {
    /// The existing main-document theme part, if present.
    ///
    /// # Errors
    /// Returns an error for an unreadable theme relationship.
    pub fn theme_xml(&self) -> Result<Option<std::sync::Arc<Vec<u8>>>> {
        let opc = self.opc_package();
        let Some(uri) = theme_target(opc)? else {
            return Ok(None);
        };
        Ok(Some(opc.get_part(&uri)?.blob_arc()))
    }

    /// Update the existing theme's palette and Latin and East Asian typefaces.
    /// Cached WordprocessingML colours remain as written throughout the package.
    ///
    /// # Errors
    /// Refuses a missing theme, protected documents, or a lossy scheme edit.
    pub fn with_theme_schemes(
        &self,
        colors: &Palette,
        fonts: &litchi_drawingml::theme::FontSet,
    ) -> Result<Self> {
        self.check_document_edit_policy()?;
        let mut next = self.clone();
        next.edit_semantic_opc("update document theme", |opc| {
            let uri =
                theme_target(opc)?.ok_or_else(|| Error::PartNotFound("document theme".into()))?;
            let part = opc.get_part_mut(&uri)?;
            if let Some(xml) = updated_schemes(part.blob(), colors, fonts)? {
                part.set_blob(xml);
            }
            Ok(())
        })?;
        Ok(next)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use litchi_opc::PackURI;
    use litchi_opc::part::BlobPart;

    fn parse_theme(xml: &[u8]) -> Result<Theme> {
        let part = BlobPart::new(
            PackURI::new("/word/theme/theme1.xml").unwrap(),
            "application/xml".to_string(),
            xml.to_vec(),
        );
        Theme::extract_from_part(&part)
    }

    #[test]
    fn test_theme_creation() {
        let theme = Theme::new();
        assert!(theme.name().is_none());
        assert!(theme.major_font().is_none());
        assert!(theme.minor_font().is_none());
        assert!(theme.color_scheme().is_none());
    }

    #[test]
    fn parses_aliased_theme_names_and_fonts() {
        let theme = parse_theme(
            br#"<d:theme xmlns:d="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:false="urn:not-drawingml" name="A &amp; B">
                <d:themeElements><d:clrScheme name="Office &amp; More"/>
                <d:fontScheme><false:majorFont><d:latin typeface="ignored"/></false:majorFont>
                <d:majorFont><false:latin typeface="ignored"/><d:latin typeface="Major &amp; Co"/></d:majorFont>
                <d:minorFont><d:latin typeface="Minor"/></d:minorFont></d:fontScheme></d:themeElements>
            </d:theme>"#,
        )
        .unwrap();
        assert_eq!(theme.name(), Some("A & B"));
        assert_eq!(theme.color_scheme(), Some("Office & More"));
        assert_eq!(theme.major_font(), Some("Major & Co"));
        assert_eq!(theme.minor_font(), Some("Minor"));
    }

    #[test]
    fn parses_strict_theme_and_rejects_malformed_xml() {
        let strict = parse_theme(
            br#"<s:theme xmlns:s="http://purl.oclc.org/ooxml/drawingml/main" name="Strict"><s:themeElements><s:fontScheme><s:majorFont><s:latin typeface="Heading"/></s:majorFont></s:fontScheme></s:themeElements></s:theme>"#,
        )
        .unwrap();
        assert_eq!(strict.name(), Some("Strict"));
        assert_eq!(strict.major_font(), Some("Heading"));

        assert!(parse_theme(
            br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="one" name="two"/>"#
        )
        .is_err());
        assert!(parse_theme(
            br#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements>"#
        )
        .is_err());
    }

    /// The two font flags are independent: neither element is checked against
    /// the schema, so one may be nested in the other and both may be open.
    #[test]
    fn nested_and_repeated_font_elements_keep_their_independent_flags() {
        const NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
        let fonts = |body: &str| {
            let theme =
                parse_theme(format!(r#"<a:theme xmlns:a="{NS}">{body}</a:theme>"#).as_bytes())
                    .unwrap();
            (
                theme.major_font().map(str::to_owned),
                theme.minor_font().map(str::to_owned),
            )
        };
        let some = |major: &str, minor: &str| (Some(major.to_owned()), Some(minor.to_owned()));

        // Both open: the first `latin` is the major font, the second the minor.
        assert_eq!(
            fonts(
                r#"<a:majorFont><a:minorFont><a:latin typeface="1"/><a:latin typeface="2"/></a:minorFont></a:majorFont>"#
            ),
            some("1", "2")
        );
        assert_eq!(
            fonts(
                r#"<a:minorFont><a:majorFont><a:latin typeface="1"/></a:majorFont><a:latin typeface="2"/></a:minorFont>"#
            ),
            some("1", "2")
        );
        // The end of the inner element leaves the outer one open.
        assert_eq!(
            fonts(
                r#"<a:majorFont><a:minorFont/><a:minorFont></a:minorFont><a:latin typeface="1"/></a:majorFont><a:minorFont><a:latin typeface="2"/></a:minorFont>"#
            ),
            some("1", "2")
        );
        assert_eq!(
            fonts(
                r#"<a:majorFont><a:minorFont><a:latin typeface="1"/></a:minorFont><a:latin typeface="2"/></a:majorFont>"#
            ),
            (Some("1".to_owned()), None)
        );
        // A nested element of the same name closes the flag for its parent.
        assert_eq!(
            fonts(
                r#"<a:majorFont><a:majorFont></a:majorFont><a:latin typeface="1"/></a:majorFont><a:minorFont><a:latin typeface="2"/><a:latin typeface="3"/></a:minorFont>"#
            ),
            (None, Some("2".to_owned()))
        );
        // An empty-element font tag opens nothing, and only the first typeface
        // of each font is kept, also across repeated elements.
        assert_eq!(
            fonts(
                r#"<a:majorFont/><a:latin typeface="0"/><a:majorFont><a:latin/><a:latin typeface="1"/><a:latin typeface="2"/></a:majorFont><a:majorFont><a:latin typeface="3"/></a:majorFont>"#
            ),
            (Some("1".to_owned()), None)
        );
    }
}

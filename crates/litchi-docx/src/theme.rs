#![expect(
    clippy::arbitrary_source_item_ordering,
    reason = "items remain grouped by OOXML schema family and package lifecycle"
)]
use crate::error::{Error, Result};
use litchi_drawingml::theme::{Color, Palette, Slot};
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
pub(crate) fn target(rels: &litchi_opc::Relationships) -> Result<Option<litchi_opc::PackURI>> {
    use litchi_opc::constants::relationship_type::THEME;
    const STRICT: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships/theme";
    let mut themes = rels
        .iter()
        .filter(|r| matches!(r.reltype(), THEME | STRICT));
    let Some(rel) = themes.next() else {
        return Ok(None);
    };
    if rel.is_external() || themes.next().is_some() {
        return Err(Error::InvalidRelationship(
            "expected one internal theme".into(),
        ));
    }
    Ok(Some(rel.target_partname()?))
}

// ECMA-376 Part 1 §17.3.2.6. A theme colour takes precedence over val,
// but some readers (including Writer) render the cached RGB. Refresh only
// direct run colours that still match the old slot, leaving other caches,
// tint/shade transforms and historical run properties intact.
fn refresh_run_colors(xml: &[u8], old: &Palette, new: &Palette) -> Result<Option<Vec<u8>>> {
    use crate::namespace::is_wordprocessing_namespace as word;
    use litchi_ooxml_common::xml::attributes::BytesStartExt as _;
    let mut reader = litchi_ooxml_common::xml::namespace::NsReader::strict(xml);
    let mut stack = Vec::new();
    let mut output = None;
    loop {
        let event = reader.read_event()?;
        let push = matches!(event, Event::Start(_));
        match event {
            Event::Start(tag) | Event::Empty(tag) => {
                let resolver = reader.resolver();
                let (ns, local) = resolver.resolve_element(tag.name());
                let name = if word(&ns) { local.as_ref() } else { b"" };
                let direct = name == b"color" && stack.ends_with(&[b"r".as_slice(), b"rPr"]);
                if push {
                    stack.push(match name {
                        b"r" => b"r".as_slice(),
                        b"rPr" => b"rPr",
                        _ => b"",
                    });
                }
                if !direct {
                    continue;
                }
                let mut val = None;
                let mut slot = None;
                for attr in tag.checked_attributes() {
                    let attr = attr.map_err(|e| Error::Xml(e.to_string()))?;
                    let (uri, key) = resolver.resolve_attribute(attr.key);
                    if !word(&uri) {
                        continue;
                    }
                    match key.as_ref() {
                        b"themeTint" | b"themeShade" => {
                            slot = None;
                            break;
                        },
                        b"themeColor" => {
                            slot = match attr.value.as_ref() {
                                b"dark1" => Some(Slot::Dark1),
                                b"dark2" => Some(Slot::Dark2),
                                b"light1" => Some(Slot::Light1),
                                b"light2" => Some(Slot::Light2),
                                b"hyperlink" => Some(Slot::Hyperlink),
                                b"followedHyperlink" => Some(Slot::FollowedHyperlink),
                                token if token.starts_with(b"accent") => {
                                    std::str::from_utf8(token).ok().and_then(Slot::from_token)
                                },
                                _ => None,
                            }
                        },
                        b"val" => val = Some(attr.value),
                        _ => {},
                    }
                }
                let (Some(slot), Some(value)) = (slot, val) else {
                    continue;
                };
                let (Some(previous), Some(rgb)) = (
                    old.color(slot).and_then(Color::effective_rgb),
                    new.color(slot).and_then(Color::effective_rgb),
                ) else {
                    continue;
                };
                if previous == rgb || !value.eq_ignore_ascii_case(previous.to_hex().as_bytes()) {
                    continue;
                }
                let start = value
                    .as_ptr()
                    .addr()
                    .checked_sub(xml.as_ptr().addr())
                    .filter(|&i| xml.get(i..i.saturating_add(6)) == Some(value.as_ref()))
                    .ok_or_else(|| Error::InvalidFormat("unavailable theme colour span".into()))?;
                output.get_or_insert_with(|| xml.to_vec())[start..start + 6]
                    .copy_from_slice(rgb.to_hex().as_bytes());
            },
            Event::End(_) => {
                stack.pop();
            },
            Event::Eof => return Ok(output),
            _ => {},
        }
    }
}

impl crate::Package {
    /// The existing main-document theme part, if present.
    ///
    /// # Errors
    /// Returns an error for an ambiguous or unreadable theme relationship.
    pub fn theme_xml(&self) -> Result<Option<std::sync::Arc<Vec<u8>>>> {
        let opc = self.opc_package();
        let Some(uri) = target(opc.main_document_part()?.rels())? else {
            return Ok(None);
        };
        Ok(Some(opc.get_part(&uri)?.blob_arc()))
    }

    /// Update the existing theme's palette and Latin and East Asian typefaces.
    /// Refresh matching untransformed RGB fallbacks on main-document runs.
    ///
    /// # Errors
    /// Refuses a missing theme, protected documents, or a lossy scheme edit.
    pub fn with_theme_schemes(
        &self,
        colors: &Palette,
        fonts: &litchi_drawingml::theme::FontSet,
    ) -> Result<Self> {
        use litchi_drawingml::theme::codec::{self, Limits};
        use litchi_opc::constants::content_type::OFC_THEME;
        self.check_document_edit_policy()?;
        let mut next = self.clone();
        next.edit_semantic_opc("update document theme", |opc| {
            let uri = target(opc.main_document_part()?.rels())?
                .ok_or_else(|| Error::PartNotFound("document theme".into()))?;
            let part = opc.get_part_mut(&uri)?;
            if !part.content_type().eq_ignore_ascii_case(OFC_THEME) {
                return Err(Error::ContentType {
                    expected: OFC_THEME.into(),
                    actual: part.content_type().into(),
                });
            }
            let limits = Limits::DEFAULT;
            let current = codec::read_for_edit(part.blob(), limits)?;
            if current.colors != *colors {
                let fragment = codec::encode_palette_fragment(colors, limits)?;
                part.set_blob(codec::replace_scheme(
                    part.blob(),
                    b"clrScheme",
                    &fragment,
                    limits,
                )?);
            }
            if current.fonts != *fonts {
                part.set_blob(codec::replace_typefaces(part.blob(), fonts, limits)?);
            }
            if current.colors != *colors {
                let main = opc.main_document_part()?;
                if let Some(xml) = refresh_run_colors(main.blob(), &current.colors, colors)? {
                    let name = main.partname().clone();
                    opc.get_part_mut(&name)?.set_blob(xml);
                }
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
    fn direct_untransformed_theme_fallbacks_follow_slot_changes() {
        let xml = br#"<x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:r><x:rPr><x:color x:themeColor="accent1" x:val='aabbcc'/><x:color x:themeColor="accent1" x:themeTint="40" x:val="AABBCC"/><x:color x:val="AABBCC"/><x:rPrChange><x:rPr><x:color x:themeColor="accent1" x:val="AABBCC"/></x:rPr></x:rPrChange></x:rPr></x:r></x:document>"#;
        let palette = |rgb| Palette::new("Office").with(Slot::Accent1, Color::rgb(rgb).unwrap());
        let updated = refresh_run_colors(xml, &palette("AABBCC"), &palette("123456"))
            .unwrap()
            .unwrap();
        assert_eq!(
            updated,
            std::str::from_utf8(xml)
                .unwrap()
                .replace("aabbcc", "123456")
                .as_bytes()
        );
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

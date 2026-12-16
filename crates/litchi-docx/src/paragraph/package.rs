//! Package relationship integration for `WordprocessingML` paragraphs.

use crate::error::Result;
use crate::hyperlink::Hyperlink;
use litchi_core::xml::ReaderOrigin;
use litchi_opc::rel::Relationships;
use quick_xml::events::Event;
use quick_xml::{Reader, XmlVersion};

use super::InlineKind;
use super::model::{Inline, InlineHyperlink, OpaqueInline, Paragraph, Run, XmlRef};
use litchi_ooxml_common::xml::attributes::BytesStartExt as _;

impl Paragraph {
    /// Return ordered direct paragraph children with hyperlinks resolved.
    ///
    /// Unlike [`Self::inlines`], direct `<w:hyperlink>` children become typed
    /// [`Inline::Hyperlink`] values. The relationship identifier remains
    /// package-internal; callers receive only the resolved link target and the
    /// hyperlink's typed direct runs. All other unknown children retain their
    /// exact fallback representation.
    ///
    /// # Errors
    ///
    /// Returns an error when paragraph XML is malformed or a hyperlink cannot
    /// be resolved safely.
    pub fn inlines_with_relationships(&self, rels: &Relationships) -> Result<Vec<Inline>> {
        let inlines = self.inlines()?;
        let _parser_admission = self.parser_admission()?;
        inlines
            .into_iter()
            .map(|candidate| match candidate {
                Inline::Unknown(opaque) if opaque.is_word_hyperlink() => {
                    Ok(Inline::Hyperlink(Box::new(parse_hyperlink(&opaque, rels)?)))
                },
                other => Ok(other),
            })
            .collect()
    }

    /// Get all hyperlinks in this paragraph.
    ///
    /// Returns a vector of `Hyperlink` objects representing all hyperlinks
    /// found in this paragraph. Requires relationships to resolve external URLs.
    ///
    /// # Arguments
    ///
    /// * `rels` - Relationships for resolving relationship IDs to URLs
    ///
    /// # Examples
    ///
    /// ```rust,ignore
    /// let para = doc.paragraph(0)?.unwrap();
    /// let hyperlinks = para.hyperlinks(&main_part.rels())?;
    /// for link in hyperlinks {
    ///     println!("Link: {} -> {:?}", link.text(), link.url());
    /// }
    /// ```
    ///
    /// # Errors
    ///
    /// Returns an error when the paragraph XML or hyperlink attributes are
    /// malformed.
    pub fn hyperlinks(&self, rels: &Relationships) -> Result<Vec<Hyperlink>> {
        let _parser_admission = self.parser_admission()?;
        Hyperlink::extract_from_paragraph(self.xml_bytes(), rels)
    }
}

impl OpaqueInline {
    /// The direct children of a wrapper paragraph child, in source order:
    /// a smart tag (`w:smartTag`), custom XML (`w:customXml`), a simple
    /// field (`w:fldSimple`, whose children are its cached result), a
    /// tracked insertion, deletion or move (`w:ins`, `w:del`, `w:moveTo`,
    /// `w:moveFrom`) or a bidirectional embedding or override (`w:dir`,
    /// `w:bdo`). They are read as [`Paragraph::inlines`] reads a
    /// paragraph's children; the wrapper's own properties
    /// (`w:smartTagPr`, `w:customXmlPr`, `w:fldData`) are not children.
    ///
    /// Returns `None` for any other kind of child.
    ///
    /// # Errors
    ///
    /// Returns an error for malformed, unterminated, or resource-exhausting
    /// XML.
    pub fn children(&self) -> Result<Option<Vec<Inline>>> {
        let root: &[u8] = match self.kind() {
            InlineKind::SmartTag => b"smartTag",
            InlineKind::CustomXml => b"customXml",
            InlineKind::SimpleField => b"fldSimple",
            InlineKind::Insertion => b"ins",
            InlineKind::Deletion => b"del",
            InlineKind::MoveTo => b"moveTo",
            InlineKind::MoveFrom => b"moveFrom",
            InlineKind::BidiEmbedding => b"dir",
            InlineKind::BidiOverride => b"bdo",
            _ => return Ok(None),
        };
        let source = self.xml_ref();
        let lease;
        let recovered;
        let inherited = if let Some(namespaces) = &self.namespaces {
            namespaces
        } else {
            lease = source.namespace_resolver()?;
            recovered = crate::namespace::resolver_bindings(&lease)?;
            lease.check()?;
            &recovered
        };
        super::codec::parse_inlines(
            source,
            inherited,
            root,
            &[b"smartTagPr", b"customXmlPr", b"fldData"],
        )
        .map(Some)
    }

    /// [`Self::children`] with hyperlinks resolved, as
    /// [`Paragraph::inlines_with_relationships`] resolves a paragraph's.
    ///
    /// # Errors
    ///
    /// Returns the errors of [`Self::children`], and an error when a
    /// hyperlink cannot be resolved safely.
    pub fn children_with_relationships(&self, rels: &Relationships) -> Result<Option<Vec<Inline>>> {
        let Some(children) = self.children()? else {
            return Ok(None);
        };
        children
            .into_iter()
            .map(|candidate| match candidate {
                Inline::Unknown(opaque) if opaque.is_word_hyperlink() => {
                    Ok(Inline::Hyperlink(Box::new(parse_hyperlink(&opaque, rels)?)))
                },
                other => Ok(other),
            })
            .collect::<Result<Vec<_>>>()
            .map(Some)
    }
}

fn parse_hyperlink(opaque: &OpaqueInline, rels: &Relationships) -> Result<InlineHyperlink> {
    let source = opaque.xml_ref();
    let xml = source.bytes();
    let mut links = Hyperlink::extract_from_paragraph(xml, rels)?;
    if links.len() != 1 {
        return Err(crate::Error::InvalidFormat(format!(
            "direct hyperlink child resolved to {} hyperlinks",
            links.len()
        )));
    }
    let link = links.remove(0);
    let mut reader = Reader::from_reader(xml);
    let origin = ReaderOrigin::of(xml);
    reader.config_mut().trim_text(false);
    let mut depth = 0usize;
    let mut capture = None::<(usize, usize)>;
    let mut runs = Vec::new();
    let mut target_frame = None;
    let mut document_location = None;
    let mut has_unmodeled_content = false;
    // Direct `m:oMath` children: unmodeled, but kept with their place
    // among the runs.
    let mut equations = Vec::new();
    let mut equation = None::<(usize, usize)>;
    let mut other_content = false;
    let mut saw_root = false;

    loop {
        let start = origin.offset(reader.buffer_position()).ok_or_else(|| {
            crate::Error::InvalidFormat("hyperlink child offset does not fit usize".into())
        })?;
        let event = reader
            .read_event()
            .map_err(|error| crate::Error::Xml(error.to_string()))?;
        let end = origin.offset(reader.buffer_position()).ok_or_else(|| {
            crate::Error::InvalidFormat("hyperlink child offset does not fit usize".into())
        })?;
        match event {
            Event::Start(element) => {
                depth = depth.checked_add(1).ok_or_else(|| {
                    crate::Error::InvalidFormat("hyperlink nesting is too deep".into())
                })?;
                if depth == 1 {
                    if saw_root || element.local_name().as_ref() != b"hyperlink" {
                        return Err(crate::Error::InvalidFormat(
                            "invalid direct hyperlink fragment root".into(),
                        ));
                    }
                    saw_root = true;
                    for attribute_result in element.checked_attributes() {
                        let attribute = attribute_result
                            .map_err(|error| crate::Error::Xml(error.to_string()))?;
                        let value = attribute
                            .decoded_and_normalized_value(XmlVersion::Explicit1_0, reader.decoder())
                            .map_err(|error| crate::Error::Xml(error.to_string()))?
                            .into_owned();
                        match attribute.key.local_name().as_ref() {
                            b"tgtFrame" => set_once(&mut target_frame, value, "w:tgtFrame")?,
                            b"docLocation" => {
                                set_once(&mut document_location, value, "w:docLocation")?;
                            },
                            _ => {},
                        }
                    }
                } else if depth == 2 {
                    if element.local_name().as_ref() == b"r" {
                        capture = Some((start, depth));
                    } else if element.local_name().as_ref() == b"oMath" {
                        has_unmodeled_content = true;
                        equation = Some((start, depth));
                    } else {
                        has_unmodeled_content = true;
                        other_content = true;
                    }
                }
            },
            Event::Empty(element) => {
                let child_depth = depth.checked_add(1).ok_or_else(|| {
                    crate::Error::InvalidFormat("hyperlink nesting is too deep".into())
                })?;
                if child_depth == 2 {
                    if element.local_name().as_ref() == b"r" {
                        runs.push(retained_run(source, start, end)?);
                    } else if element.local_name().as_ref() == b"oMath" {
                        has_unmodeled_content = true;
                        equations.push((runs.len(), retained_xml(source, start, end)?));
                    } else {
                        has_unmodeled_content = true;
                        other_content = true;
                    }
                }
            },
            Event::End(_) => {
                if let Some((run_start, run_depth)) = capture
                    && depth == run_depth
                {
                    runs.push(retained_run(source, run_start, end)?);
                    capture = None;
                }
                if let Some((math_start, math_depth)) = equation
                    && depth == math_depth
                {
                    equations.push((runs.len(), retained_xml(source, math_start, end)?));
                    equation = None;
                }
                depth = depth.checked_sub(1).ok_or_else(|| {
                    crate::Error::InvalidFormat("invalid hyperlink nesting".into())
                })?;
            },
            Event::Text(text) if depth == 1 => {
                if text.as_ref().iter().any(|byte| !byte.is_ascii_whitespace()) {
                    has_unmodeled_content = true;
                    other_content = true;
                }
            },
            Event::CData(text) if depth == 1 => {
                if text.as_ref().iter().any(|byte| !byte.is_ascii_whitespace()) {
                    has_unmodeled_content = true;
                    other_content = true;
                }
            },
            Event::Eof if depth != 0 || capture.is_some() => {
                return Err(crate::Error::InvalidFormat(
                    "unterminated hyperlink XML".into(),
                ));
            },
            Event::Eof => break,
            Event::Comment(_)
            | Event::Decl(_)
            | Event::PI(_)
            | Event::DocType(_)
            | Event::GeneralRef(_)
            | Event::Text(_)
            | Event::CData(_) => {},
        }
    }
    if !saw_root {
        return Err(crate::Error::InvalidFormat(
            "hyperlink XML has no root".into(),
        ));
    }
    // parse_inlines shares a scope only for unmanaged fragments without
    // namespace declarations. Every run then inherits the same bindings.
    // Otherwise retain the lazy owner scan, including its admission checks.
    if let Some(scope) = &opaque.namespaces {
        for run in &mut runs {
            run.namespaces = Some(std::sync::Arc::clone(scope));
        }
    }
    Ok(InlineHyperlink::new(
        link,
        runs,
        target_frame,
        document_location,
        has_unmodeled_content,
    )
    .with_equations(equations, other_content))
}

/// The self-contained XML of `source[start..end]`.
fn retained_xml(source: &XmlRef, start: usize, end: usize) -> Result<String> {
    let invalid = || crate::Error::InvalidFormat("hyperlink equation range is invalid".into());
    let length = end.checked_sub(start).ok_or_else(invalid)?;
    let start = u32::try_from(start).map_err(|_| invalid())?;
    let length = u32::try_from(length).map_err(|_| invalid())?;
    let range = source.subrange(start, length).ok_or_else(invalid)?;
    let bytes = range.self_contained_bytes()?;
    String::from_utf8(bytes.into_owned()).map_err(|error| crate::Error::Xml(error.to_string()))
}

fn retained_run(source: &XmlRef, start: usize, end: usize) -> Result<Run> {
    let length = end
        .checked_sub(start)
        .ok_or_else(|| crate::Error::InvalidFormat("hyperlink run range is inverted".into()))?;
    let start = u32::try_from(start).map_err(|_conversion_error| {
        crate::Error::InvalidFormat("hyperlink run offset does not fit u32".into())
    })?;
    let length = u32::try_from(length).map_err(|_conversion_error| {
        crate::Error::InvalidFormat("hyperlink run length does not fit u32".into())
    })?;
    let range = source.subrange(start, length).ok_or_else(|| {
        crate::Error::InvalidFormat("hyperlink run range exceeds source XML".into())
    })?;
    Ok(Run::from_xml_ref(range))
}

fn set_once(slot: &mut Option<String>, value: String, name: &str) -> Result<()> {
    if slot.replace(value).is_some() {
        return Err(crate::Error::InvalidFormat(format!(
            "hyperlink has duplicate {name}"
        )));
    }
    Ok(())
}

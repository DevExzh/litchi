//! The ordered content shared by text exports that omit review comments.

use std::borrow::Cow;

use litchi_core::{Error, Result};
use memchr::memmem::find;
use quick_xml::{NsReader, events::Event, name::QName};

use super::codec::{Hyperlinks, parse_hyperlinks};
use super::{Document, SourceBackedDocument};
use crate::elements::field::NoteBodies;
use crate::elements::parser::{OrderElement, Parser};
use crate::elements::text::{ListLabel, Numbering};
use crate::elements::xml::{OFFICE_NAMESPACE, TEXT_NAMESPACE, XLINK_NAMESPACE, is_bound};
use crate::note::Note;
use crate::note::{NoteClass, Notes};

/// Text outside review annotations and tracked change declarations. Text selected by a
/// ranged annotation belongs to the document and stays in this projection.
pub struct TextContent<'a> {
    content: Cow<'a, str>,
    styles: Option<Cow<'a, str>>,
    owner: Owner<'a>,
}

enum Owner<'a> {
    Eager(&'a Document),
    Source(&'a SourceBackedDocument),
}

impl Document {
    /// Read the document's text content with review annotations omitted.
    pub fn text_content(&self) -> Result<TextContent<'_>> {
        TextContent::new(
            self.transaction_content_xml(),
            self.transaction_styles_xml(),
            Owner::Eager(self),
        )
    }
}

impl SourceBackedDocument {
    /// Read the retained text content with review annotations omitted.
    pub fn text_content(&self) -> Result<TextContent<'_>> {
        let text = TextContent::new(self.content_xml()?, self.styles_xml()?, Owner::Source(self));
        self.source_version()?;
        text
    }
}

impl<'a> TextContent<'a> {
    fn new(content: &'a str, styles: Option<&'a str>, owner: Owner<'a>) -> Result<Self> {
        Ok(Self {
            content: without_review_history(content)?,
            styles: styles.map(without_review_history).transpose()?,
            owner,
        })
    }

    /// Paragraphs, headings, lists and tables in document order.
    pub fn elements(&self) -> Result<Vec<OrderElement>> {
        Parser::parse_elements_in_order(&self.content)
    }

    /// Display blocks with lists expanded in place. Generated labels are
    /// returned separately from paragraph text and included in table cells.
    pub fn labeled_elements(
        &self,
    ) -> Result<impl Iterator<Item = (OrderElement, Option<ListLabel>)>> {
        Ok(self
            .display_blocks(false)?
            .map(|(element, label, _)| (element, label)))
    }

    /// Display paragraphs and tables with their optional body pictures.
    /// Image export omits tracked deletions and drawing metadata from the prose.
    ///
    /// # Errors
    ///
    /// Fails on an invalid projection or a picture with no owning display block.
    pub fn display_blocks(
        &self,
        include_images: bool,
    ) -> Result<impl Iterator<Item = (OrderElement, Option<ListLabel>, Vec<crate::Image>)>> {
        let mut anchors = Vec::new();
        let capture = include_images.then_some(&mut anchors);
        let mut labels = Vec::new();
        let content = crate::elements::text::display_source(&self.content, self.styles.as_deref());
        // Ordinary paragraphs need no counter, display-label or frame state.
        let elements = if crate::elements::text::ListStyles::needed(&content)
            || find(content.as_bytes(), b"text-box").is_some()
        {
            let mut numbering = Numbering::new(&content, self.styles.as_deref());
            Parser::ordered(&content, Some((&mut numbering, &mut labels)), true, capture)?
        } else {
            Parser::ordered(&content, None, true, capture)?
        };
        let mut pictures = Vec::new();
        if !anchors.is_empty() {
            pictures
                .try_reserve_exact(elements.len())
                .map_err(|source| Error::Allocation {
                    resource: "ODT block images",
                    source,
                })?;
            pictures.resize_with(elements.len(), Vec::new);
            use litchi_odf_common::media::positioned_images;
            let images = match self.owner {
                Owner::Eager(doc) => {
                    positioned_images(&content, Some(&doc.transaction_package().package()?))
                },
                Owner::Source(doc) => positioned_images(&content, Some(&doc.package)),
            }?;
            // Resolve by exact tag offset. The media scanner may also have
            // visited images in deleted content, outside the displayed flow.
            let mut images = images.into_iter();
            for (slot, at) in anchors {
                let Some((_, image)) = images.find(|(offset, _)| *offset == at) else {
                    return Err(Error::InvalidFormat("missing ODT picture at anchor".into()));
                };
                if elements.get(slot).is_none_or(Option::is_none) {
                    return Err(Error::InvalidFormat("unanchored ODT picture".into()));
                }
                if image.alternative_index == 0 {
                    pictures[slot].push(image);
                }
            }
        }
        let mut labels = labels.into_iter().peekable();
        Ok(elements
            .into_iter()
            .enumerate()
            .filter_map(move |(index, element)| {
                let element = element?;
                let label = labels
                    .next_if(|(slot, _)| *slot == index)
                    .map(|(_, label)| label);
                let attached = pictures
                    .get_mut(index)
                    .map(std::mem::take)
                    .unwrap_or_default();
                Some((element, label, attached))
            }))
    }

    /// The inline hyperlinks outside review comments.
    pub fn hyperlinks(&self) -> Result<Vec<(String, String)>> {
        parse_hyperlinks(&self.content)
    }

    /// The footnotes and endnotes outside review comments.
    pub fn notes(&self) -> Result<Vec<Note>> {
        crate::note::parse_notes(&self.content)
    }

    /// Whether the content or its styles contain an image.
    pub fn has_images(&self) -> Result<bool> {
        Ok(!self.images(None)?.is_empty())
    }

    fn images(
        &self,
        observer: Option<&mut litchi_odf_common::media::ContentObserver<'_>>,
    ) -> Result<Vec<crate::Image>> {
        match self.owner {
            Owner::Eager(document) => {
                document.images_in_parts(&self.content, self.styles.as_deref(), observer)
            },
            Owner::Source(document) => {
                document.images_in_parts(&self.content, self.styles.as_deref(), observer)
            },
        }
    }

    /// The first kind of content whose source placement is required for Markdown.
    /// Hyperlink diagnostics precede footnote diagnostics, which precede images.
    pub fn placement_feature(&self) -> Result<Option<PlacementFeature>> {
        // A proven link takes precedence even over errors in lower-priority
        // features. Validate all hyperlinks, including those after this link.
        if has_unambiguous_link(&self.content) && !self.hyperlinks()?.is_empty() {
            return Ok(Some(PlacementFeature::Hyperlinks));
        }
        // No local name can be spelled using XML character references.
        // False positives take the ordinary namespace-aware validation path.
        let bytes = self.content.as_bytes();
        let possible_note = find(bytes, b":note").is_some() || find(bytes, b"<note").is_some();
        let possible_link = crate::elements::xml::possible_element(bytes, [b":a", b"<a"]);
        if !possible_note && !possible_link {
            return self
                .has_images()
                .map(|found| found.then_some(PlacementFeature::Images));
        }
        let mut links = Ok(Hyperlinks::default());
        let mut notes = Ok(Notes::default());
        let mut bodies = Ok(NoteBodies::default());
        let mut complete = false;
        let images = self.images(Some(&mut |reader, ns, event| {
            if matches!(event, Event::Eof) {
                complete = true;
                return;
            }
            let text = is_bound(ns, TEXT_NAMESPACE);
            if possible_link
                && let Ok(scan) = &mut links
                && let Err(error) = scan.event(reader, text, event)
            {
                links = Err(error);
            }
            if possible_note
                && let Ok(scan) = &mut notes
                && let Err(error) = scan.event(reader, text, event)
            {
                notes = Err(error);
            }
            if possible_note
                && let Ok(scan) = &mut bodies
                && let Err(error) = scan.event(reader, ns, event)
            {
                bodies = Err(error);
            }
        }));
        // An image or package error can interrupt the shared traversal. Complete the
        // higher-priority projections before reporting that error.
        let hyperlinks = if complete {
            links?.finish()?
        } else {
            self.hyperlinks()?
        };
        if !hyperlinks.is_empty() {
            return Ok(Some(PlacementFeature::Hyperlinks));
        }
        let notes = if complete {
            notes?.finish(|| bodies?.finish())?
        } else {
            self.notes()?
        };
        if notes.iter().any(|note| note.class() == NoteClass::Footnote) {
            return Ok(Some(PlacementFeature::Footnotes));
        }
        Ok((!images?.is_empty()).then_some(PlacementFeature::Images))
    }
}

/// Document content that needs its source placement to be exported faithfully.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PlacementFeature {
    /// An inline hyperlink.
    Hyperlinks,
    /// A footnote reference and its body.
    Footnotes,
    /// An image in the content or its styles.
    Images,
}

/// Recognize a link in ordinary producer XML without walking its ancestors.
/// The document element binds both names. No intervening declaration can
/// rebind them, and no comment, CDATA, DTD or PI can enclose the candidate.
/// Other spellings and scopes use the shared namespace-aware scanner.
fn has_unambiguous_link(xml: &str) -> bool {
    let bytes = xml.as_bytes();
    let Some(at) = find(bytes, b"<text:a ") else {
        return false;
    };
    let mut root = NsReader::from_reader(bytes);
    loop {
        match root.read_event() {
            Ok(Event::Decl(_)) => {},
            Ok(Event::Text(text)) if text.as_ref().iter().all(u8::is_ascii_whitespace) => {},
            Ok(Event::Start(_)) => break,
            _ => return false,
        }
    }
    if !is_bound(
        &root.resolver().resolve_element(QName(b"text:a")).0,
        TEXT_NAMESPACE,
    ) || !is_bound(
        &root.resolver().resolve_attribute(QName(b"xlink:href")).0,
        XLINK_NAMESPACE,
    ) {
        return false;
    }
    let mut candidate = quick_xml::Reader::from_reader(&bytes[at..]);
    let Ok(Event::Start(tag) | Event::Empty(tag)) = candidate.read_event() else {
        return false;
    };
    let end = bytes.len() - candidate.get_ref().len();
    let root_end = bytes.len() - root.get_ref().len();
    let Some(prefix) = bytes.get(root_end..end) else {
        return false;
    };
    if at < root_end
        || [b"<!".as_slice(), b"<?", b"xmlns:text", b"xmlns:xlink"]
            .iter()
            .any(|marker| find(prefix, marker).is_some())
    {
        return false;
    }
    tag.attributes()
        .with_checks(false)
        .any(|attr| attr.is_ok_and(|attr| attr.key.as_ref() == b"xlink:href"))
}

fn without_review_history(content: &str) -> Result<Cow<'_, str>> {
    if find(content.as_bytes(), b"annotation").is_none()
        && find(content.as_bytes(), b"tracked-changes").is_none()
    {
        return Ok(Cow::Borrowed(content));
    }
    let offsets = crate::core::private::XmlOffsets::new(content);
    let mut reader = NsReader::from_str(content);
    let mut output = String::new();
    let mut copied = 0;
    let xml_error = |error| Error::InvalidFormat(format!("invalid ODT review XML: {error}"));
    loop {
        let start = offsets.position(reader.buffer_position())?;
        let (ns, event) = reader.read_resolved_event().map_err(xml_error)?;
        match event {
            Event::Eof => break,
            Event::Start(ref tag) | Event::Empty(ref tag)
                if (is_bound(&ns, OFFICE_NAMESPACE)
                    && matches!(tag.local_name().as_ref(), b"annotation" | b"annotation-end"))
                    || (is_bound(&ns, TEXT_NAMESPACE)
                        && tag.local_name().as_ref() == b"tracked-changes") =>
            {
                if matches!(event, Event::Start(_)) {
                    reader.read_to_end(tag.name()).map_err(xml_error)?;
                }
                if copied == 0 {
                    output.try_reserve_exact(content.len()).map_err(|source| {
                        Error::Allocation {
                            resource: "ODT text outside annotations",
                            source,
                        }
                    })?;
                }
                output.push_str(
                    content
                        .get(copied..start)
                        .ok_or_else(|| Error::InvalidFormat("invalid ODT review range".into()))?,
                );
                copied = offsets.position(reader.buffer_position())?;
            },
            _ => {},
        }
    }
    if copied == 0 {
        Ok(Cow::Borrowed(content))
    } else {
        output.push_str(
            content
                .get(copied..)
                .ok_or_else(|| Error::InvalidFormat("invalid ODT review suffix".into()))?,
        );
        Ok(Cow::Owned(output))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn history_is_never_a_display_block() {
        let xml = r#"<o:document xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:c="urn:oasis:names:tc:opendocument:xmlns:text:1.0" o:version="1.3" o:mimetype="application/vnd.oasis.opendocument.text">
            <o:body><o:text><c:tracked-changes><c:changed-region c:id="d"><c:deletion><c:p>Deleted</c:p></c:deletion></c:changed-region></c:tracked-changes>
            <c:p>Current<c:change c:change-id="d"/></c:p></o:text></o:body></o:document>"#;
        let document = crate::flat::Document::from_bytes(xml.as_bytes())
            .unwrap()
            .to_package()
            .unwrap()
            .document()
            .unwrap();
        let content = document.text_content().unwrap();
        for images in [false, true] {
            let mut blocks = content.display_blocks(images).unwrap();
            let (OrderElement::Paragraph(p), ..) = blocks.next().unwrap() else {
                panic!("expected current paragraph")
            };
            assert_eq!(p.text().unwrap(), "Current");
            assert!(blocks.next().is_none());
        }
    }

    #[test]
    fn independent_note_slots_keep_host_order_and_item_labels() {
        use std::fmt::Write;
        let mut xml = String::from(
            r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
        <office:styles><t:list-style style:name="L"><t:list-level-style-number t:level="1" style:num-format="1" style:num-suffix="."/></t:list-style></office:styles>
        <office:body><office:text>"#,
        );
        for i in 1..=256 {
            write!(xml, r#"<t:p>Left{i}<t:note t:id="n{i}" t:note-class="endnote"><t:note-citation>{i}</t:note-citation><t:note-body><t:p>Heading{i}</t:p><t:list t:style-name="L"><t:list-item><t:p>First</t:p></t:list-item><t:list-item><t:p>Last</t:p></t:list-item></t:list></t:note-body></t:note>Right</t:p>"#).unwrap();
        }
        xml.push_str("</office:text></office:body></office:document>");
        let document = crate::flat::Document::from_bytes(xml.as_bytes())
            .unwrap()
            .to_package()
            .unwrap()
            .document()
            .unwrap();
        let content = document.text_content().unwrap();
        assert_eq!(content.placement_feature().unwrap(), None);
        let mut blocks = content.labeled_elements().unwrap().map(|(element, label)| {
            let OrderElement::Paragraph(p) = element else {
                panic!("expected paragraph")
            };
            (p.text().unwrap(), label.map(|l| l.text))
        });
        for i in 1..=256 {
            assert_eq!(blocks.next(), Some((format!("Left{i}Right"), None)));
            assert_eq!(blocks.next(), Some((format!("Heading{i}"), None)));
            assert_eq!(blocks.next(), Some(("First".into(), Some("1.".into()))));
            assert_eq!(blocks.next(), Some(("Last".into(), Some("2.".into()))));
        }
        assert!(blocks.next().is_none());
    }

    #[test]
    fn plain_paragraphs_and_alternate_prefix_links_keep_their_placement() {
        let base = r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:body><office:text><t:p>BODY</t:p></office:text></office:body></office:document>"#;
        for (body, placement) in [
            ("Plain", None),
            (
                r#"<t:a
                xlink:href="target">Link</t:a>"#,
                Some(PlacementFeature::Hyperlinks),
            ),
            (
                r#"<a xmlns="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xlink:href="target"/>"#,
                Some(PlacementFeature::Hyperlinks),
            ),
            (
                r#"<t:note t:note-class="footnote"><t:note-citation>1</t:note-citation><t:note-body><t:p>Note</t:p></t:note-body></t:note>"#,
                Some(PlacementFeature::Footnotes),
            ),
        ] {
            let flat = base.replace("BODY", body);
            let document = crate::flat::Document::from_bytes(flat.as_bytes())
                .unwrap()
                .to_package()
                .unwrap()
                .document()
                .unwrap();
            let content = document.text_content().unwrap();
            assert_eq!(content.placement_feature().unwrap(), placement);
            if placement.is_none() {
                let elements = content.labeled_elements().unwrap().collect::<Vec<_>>();
                assert_eq!(elements.len(), 1);
                assert!(matches!(elements[0], (OrderElement::Paragraph(_), None)));
            }
        }
    }

    #[test]
    fn hyperlink_shortcut_requires_a_bound_element_and_attribute() {
        let root = r#"<r xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink">"#;
        let link = r#"<text:a xlink:href="target"/>"#;
        assert!(has_unambiguous_link(&format!("{root}<p>{link}</p></r>")));
        for fragment in [
            format!("<![CDATA[{link}]]>"),
            format!("<!--{link}-->"),
            format!(r#"<p xmlns:text="urn:foreign">{link}</p>"#),
            link.replace(" xlink:href", r#" xmlns:xlink="urn:foreign" xlink:href"#),
            r#"<text:a title="xlink:href"/>"#.to_owned(),
        ] {
            assert!(!has_unambiguous_link(&format!("{root}{fragment}</r>")));
        }
    }
    #[test]
    fn a_proven_link_still_validates_later_links() {
        let flat = r#"<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"><office:body><office:text><text:p><text:a xlink:href="first"/><text:a xlink:href="second"><text:a xlink:href="nested"/></text:a></text:p></office:text></office:body></office:document>"#;
        let package = crate::flat::Document::from_bytes(flat.as_bytes())
            .unwrap()
            .to_package()
            .unwrap();
        let document = package.document().unwrap();
        let content = document.text_content().unwrap();
        let ordinary = content.hyperlinks().unwrap_err().to_string();
        assert!(ordinary.contains("nested text:a"));
        assert_eq!(
            content.placement_feature().unwrap_err().to_string(),
            ordinary
        );
    }
}

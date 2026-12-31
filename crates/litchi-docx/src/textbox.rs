#![expect(
    clippy::shadow_reuse,
    reason = "parser bindings are intentionally refined after validation"
)]
#![expect(
    clippy::similar_names,
    reason = "domain names mirror distinct OOXML roles"
)]
#![expect(
    clippy::struct_excessive_bools,
    reason = "the public model preserves independent OOXML flags"
)]
//! Bounded, inert `DrawingML` text-box and `WordArt` inventory for a DOCX main document.
//!
//! A Word text box is anchored in the document body as a `w:drawing` element
//! holding a wordprocessing shape (`wps:wsp`) whose `wps:txbx` carries a rich
//! word-processing story (`w:txbxContent`) and whose `wps:bodyPr` carries the
//! text-body properties (insets, vertical anchor, direction, wrap, autofit,
//! columns). `WordArt` is the same shape with an `a:prstTxWarp` text warp preset
//! plus optional Word 2010 text fill/outline/effect styling on the runs.
//!
//! Documents written for compatibility wrap the `DrawingML` form in
//! `mc:AlternateContent`; markup-compatibility processing then surfaces the
//! legacy VML `w:pict` fallback (`v:textbox` inside a VML shape). This module
//! therefore recognizes both representations, in both the transitional and
//! the ISO Strict namespace dialects.
//!
//! [`load_text_boxes`] parses the main document part into a typed inventory.
//! Everything is treated as inert metadata: linked OLE objects, scripts, and
//! style bodies are never interpreted or followed.

use crate::error::{Error, Result};
use crate::namespace::{is_wordprocessing_namespace, word_attribute_value};
use litchi_drawingml::geom::{Preset, TextPreset};
pub use litchi_drawingml::text::{
    Anchor as TextVerticalAnchor, Autofit as TextBoxAutofit, Columns, Coordinate32,
    Direction as TextDirection, Underline as TextUnderline, Wrap as TextWrap,
};
use litchi_drawingml::text::{parse_bool, parse_on_off};
use litchi_ooxml_common::mce::process_ooxml;
use litchi_ooxml_common::xml::{
    decode_xml_reference, is_drawingml_name, unqualified_attribute_value, xsd_token_atom,
};
use quick_xml::XmlVersion;
use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;

pub(crate) const WPS_NAMESPACE: &[u8] =
    b"http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
const WP_NAMESPACE: &[u8] =
    b"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const STRICT_WP_NAMESPACE: &[u8] = b"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing";
const VML_NAMESPACE: &[u8] = b"urn:schemas-microsoft-com:vml";
const WORD_2010_NAMESPACE: &[u8] = b"http://schemas.microsoft.com/office/word/2010/wordml";

/// ECMA-376 default left/right text inset (0.1 inch) when `lIns`/`rIns` are absent.
const DEFAULT_HORIZONTAL_INSET_EMU: i32 = 91440;
/// ECMA-376 default top/bottom text inset (0.05 inch) when `tIns`/`bIns` are absent.
const DEFAULT_VERTICAL_INSET_EMU: i32 = 45720;

const MAX_DOCUMENT_XML: usize = 32 * 1024 * 1024;
const MAX_TEXT_BOXES: usize = 256;
const MAX_DEPTH: usize = 128;
const MAX_NODES: usize = 200_000;
const MAX_TEXT_BYTES: usize = 1024 * 1024;

/// How a text box is anchored in the document flow.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
#[repr(u8)]
pub enum TextBoxAnchor {
    /// `wp:inline` — the shape flows with the surrounding text.
    Inline,
    /// `wp:anchor` — the shape floats relative to a page anchor.
    Floating,
    /// Legacy VML `w:pict` markup (markup-compatibility fallback).
    #[default]
    Vml,
}

/// Text insets of the shape body (`wps:bodyPr` `lIns`/`tIns`/`rIns`/`bIns`).
///
/// Missing attributes fall back to the ECMA-376 defaults (0.1 inch horizontal,
/// 0.05 inch vertical).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TextBoxInsets {
    /// Left inset.
    pub left: Coordinate32,
    /// Top inset.
    pub top: Coordinate32,
    /// Right inset.
    pub right: Coordinate32,
    /// Bottom inset.
    pub bottom: Coordinate32,
}

impl Default for TextBoxInsets {
    fn default() -> Self {
        Self {
            left: Coordinate32::from(DEFAULT_HORIZONTAL_INSET_EMU),
            top: Coordinate32::from(DEFAULT_VERTICAL_INSET_EMU),
            right: Coordinate32::from(DEFAULT_HORIZONTAL_INSET_EMU),
            bottom: Coordinate32::from(DEFAULT_VERTICAL_INSET_EMU),
        }
    }
}

/// Text-body properties of a shape (`wps:bodyPr`).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct TextBoxBodyProperties {
    /// Text insets.
    pub insets: TextBoxInsets,
    /// Vertical anchoring of the text.
    pub vertical_anchor: TextVerticalAnchor,
    /// Whether the anchor point is horizontally centered (`anchorCtr`).
    pub anchor_center: bool,
    /// Text direction.
    pub direction: TextDirection,
    /// Text wrap behavior.
    pub wrap: TextWrap,
    /// Autofit behavior.
    pub autofit: TextBoxAutofit,
    /// Number of text columns (`numCol`; 1 when absent).
    pub column_count: Columns,
    /// Whether paragraph spacing is ignored in the first and last paragraphs
    /// (`spcFirstLastPara`).
    pub space_first_last_paragraph: bool,
}

impl Default for TextBoxBodyProperties {
    fn default() -> Self {
        Self {
            insets: TextBoxInsets::default(),
            vertical_anchor: TextVerticalAnchor::default(),
            anchor_center: false,
            direction: TextDirection::default(),
            wrap: TextWrap::default(),
            autofit: TextBoxAutofit::default(),
            // ECMA-376 defaults `numCol` to a single column.
            column_count: Columns::ONE,
            space_first_last_paragraph: false,
        }
    }
}

/// Inert `WordArt` styling discovered on a shape.
///
/// Styling bodies (fill/outline/effect definitions) are deliberately not
/// parsed; only their presence is recorded.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct WordArt {
    /// The text warp preset (`a:prstTxWarp`), when declared.
    pub warp: Option<TextPreset>,
    /// At least one run carries Word 2010 text fill styling (`w14:textFill`).
    pub has_text_fill: bool,
    /// At least one run carries Word 2010 text outline styling (`w14:textOutline`).
    pub has_text_outline: bool,
    /// At least one run carries Word 2010 text effect styling (`w14:textEffects`).
    pub has_text_effects: bool,
}

/// A text run inside a text-box paragraph.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct TextBoxRun {
    /// Run text with tabs and breaks resolved to `\t` and `\n`.
    pub text: String,
    /// Explicit bold toggle, when declared.
    pub bold: Option<bool>,
    /// Explicit italic toggle, when declared.
    pub italic: Option<bool>,
    /// Exact underline style, when declared.
    pub underline: Option<TextUnderline>,
}

/// A paragraph inside a text-box story.
#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct TextBoxParagraph {
    /// The paragraph's runs in document order.
    pub runs: Vec<TextBoxRun>,
}

impl TextBoxParagraph {
    /// Concatenated paragraph text.
    #[must_use]
    pub fn text(&self) -> String {
        self.runs.iter().map(|run| run.text.as_str()).collect()
    }
}

/// A typed, inert text box or `WordArt` shape anchored in a Word document.
#[derive(Clone, Debug)]
pub struct TextBox {
    /// Drawing element ID (`wp:docPr@id` / `wps:cNvSpPr@id`), when declared.
    pub id: Option<u32>,
    /// Shape name, when declared (`wp:docPr@name`, or the VML shape `id`).
    pub name: Option<String>,
    /// How the shape is anchored in the document flow.
    pub anchor: TextBoxAnchor,
    /// Preset geometry of the shape, when declared.
    pub preset: Option<Preset>,
    /// Text-body properties (ECMA-376 defaults when `wps:bodyPr` is absent,
    /// which is always the case for the VML fallback representation).
    pub body: TextBoxBodyProperties,
    /// `WordArt` warp preset and styling presence flags, when the shape is `WordArt`.
    pub word_art: Option<WordArt>,
    /// The text-box story as paragraphs with runs.
    pub paragraphs: Vec<TextBoxParagraph>,
}

impl TextBox {
    /// Whether this shape carries `WordArt` styling.
    #[must_use]
    pub fn is_word_art(&self) -> bool {
        self.word_art.is_some()
    }

    /// All text of the story, one line per paragraph.
    pub fn text(&self) -> String {
        self.paragraphs
            .iter()
            .map(TextBoxParagraph::text)
            .collect::<Vec<_>>()
            .join("\n")
    }
}

/// Per-shape parse state while streaming the document XML.
#[derive(Default)]
struct ShapeBuilder {
    anchor: TextBoxAnchor,
    id: Option<u32>,
    name: Option<String>,
    preset: Option<Preset>,
    body: TextBoxBodyProperties,
    has_story: bool,
    warp: Option<TextPreset>,
    from_word_art: bool,
    legacy_word_art: bool,
    text_fill: bool,
    text_outline: bool,
    text_effects: bool,
    paragraphs: Vec<TextBoxParagraph>,
    paragraph: Option<TextBoxParagraph>,
    run: Option<TextBoxRun>,
    in_run_properties: bool,
    in_text: bool,
    in_content: bool,
    stories: Vec<Span>,
}

impl ShapeBuilder {
    /// Push text into the open run, enforcing the aggregate text cap.
    fn push_text(&mut self, text: &str, total: &mut usize) -> Result<()> {
        *total = total
            .checked_add(text.len())
            .ok_or_else(|| limit("text bytes"))?;
        if *total > MAX_TEXT_BYTES {
            return Err(limit("text bytes"));
        }
        if let Some(run) = self.run.as_mut() {
            run.text.push_str(text);
        }
        Ok(())
    }

    fn finish(self) -> Option<TextBox> {
        let warped = self.warp.is_some_and(|warp| warp != TextPreset::NoShape);
        let styled = self.text_fill || self.text_outline || self.text_effects;
        let word_art = if warped || self.from_word_art || self.legacy_word_art || styled {
            Some(WordArt {
                warp: self.warp,
                has_text_fill: self.text_fill,
                has_text_outline: self.text_outline,
                has_text_effects: self.text_effects,
            })
        } else {
            None
        };
        // A bodyPr is required even on a geometric shape without a text story.
        if !self.has_story && word_art.is_none() {
            return None;
        }
        Some(TextBox {
            id: self.id,
            name: self.name,
            anchor: self.anchor,
            preset: self.preset,
            body: self.body,
            word_art,
            paragraphs: self.paragraphs,
        })
    }
}

/// Load the typed, inert text-box and `WordArt` inventory anchored in a main
/// document part.
///
/// `xml_bytes` is the raw `word/document.xml` content; markup-compatibility
/// processing is applied so `mc:AlternateContent` fallbacks resolve to the
/// representation this inventory reads. Shapes are returned in document
/// order, with shapes nested inside another shape's story finishing first.
///
/// # Errors
///
/// Returns an error if the operation cannot be completed.
pub fn load_text_boxes(xml_bytes: &[u8]) -> Result<Vec<TextBox>> {
    if xml_bytes.len() > MAX_DOCUMENT_XML {
        return Err(limit("document XML bytes"));
    }
    let processed = process_ooxml(xml_bytes)?;
    if processed.len() > MAX_DOCUMENT_XML {
        return Err(limit("processed document XML bytes"));
    }
    Ok(parse_text_boxes(processed.as_ref())?
        .into_iter()
        .map(|(text_box, _)| text_box)
        .collect())
}

/// The text boxes of the visible main document `xml`, each with the place of
/// its story, from one walk.
pub(crate) fn load_with_stories(
    xml: &std::sync::Arc<Vec<u8>>,
) -> Result<Vec<(TextBox, Option<Story>)>> {
    if xml.len() > MAX_DOCUMENT_XML {
        return Err(limit("document XML bytes"));
    }
    Ok(parse_text_boxes(xml)?
        .into_iter()
        .map(|(text_box, spans)| {
            let story = (!spans.is_empty()).then(|| Story {
                xml: std::sync::Arc::clone(xml),
                spans,
            });
            (text_box, story)
        })
        .collect())
}

/// The story of a text box: its place in the main document, indexed when
/// [`Self::blocks`] asks for it. `WordArt` may have no story; a grouped
/// drawing holds the stories of all its shapes.
#[derive(Clone, Debug)]
pub struct Story {
    xml: std::sync::Arc<Vec<u8>>,
    spans: Vec<Span>,
}

impl Story {
    /// Locate the physical text-box story containing a visible paragraph.
    /// A grouped drawing has a separate story for each member. Returns the
    /// source element range and the number of direct paragraphs preceding it
    /// in the group. A missing or ambiguous drawing has no writable range.
    ///
    /// # Errors
    /// Returns an error for malformed drawing markup or an invalid block index.
    pub fn source_member(
        &self,
        source: &[u8],
        shape: &TextBox,
        paragraph: Option<litchi_core::Position>,
    ) -> Result<Option<(std::ops::Range<usize>, usize)>> {
        let (member, preceding) = if self.spans.len() == 1 {
            (0, 0)
        } else {
            let Some(p) = paragraph else { return Ok(None) };
            let blocks = self.blocks()?;
            let Some(block) = blocks.nth(crate::BlockKind::Paragraph, p) else {
                return Ok(None);
            };
            let base = self.xml.as_ptr().addr();
            let start = block.xml_bytes().as_ptr().addr();
            let Some(index) = self.spans.iter().position(|s| {
                let from = base + s.start as usize;
                (from..from + s.length as usize).contains(&start)
            }) else {
                return Ok(None);
            };
            let first = base + self.spans[index].start as usize;
            let count = blocks
                .iter()
                .take_while(|b| b.xml_bytes().as_ptr().addr() < first)
                .filter(|b| b.direct_position().is_some() && b.paragraph().is_some())
                .count();
            (index, count)
        };
        let span = if self.xml.as_slice() == source {
            &self.spans[member]
        } else {
            if source.len() > MAX_DOCUMENT_XML {
                return Err(limit("document XML bytes"));
            }
            let mut boxes = parse_text_boxes(source)?
                .into_iter()
                .filter(|(candidate, _)| {
                    candidate.id == shape.id
                        && candidate.anchor == shape.anchor
                        && candidate.name == shape.name
                });
            let Some((_, spans)) = boxes.next() else {
                return Ok(None);
            };
            if boxes.next().is_some() || spans.len() != self.spans.len() {
                return Ok(None);
            }
            let span = &spans[member];
            let active = litchi_ooxml_common::mce::active_offsets(
                source,
                &[span.start],
                &crate::parts::document_part::visible_document_capabilities(),
                &Default::default(),
            )?;
            if active.is_empty() {
                return Ok(None);
            }
            return Ok(Some((
                span.start as usize..(span.start + span.length) as usize,
                preceding,
            )));
        };
        Ok(Some((
            span.start as usize..(span.start + span.length) as usize,
            preceding,
        )))
    }

    /// The paragraphs and tables of the story, for a grouped drawing those
    /// of each shape in document order.
    ///
    /// # Errors
    /// Returns an error for malformed markup.
    pub fn blocks(&self) -> Result<crate::Blocks> {
        crate::Blocks::index_all(
            &self.xml,
            self.spans
                .iter()
                .map(|span| (span.start, span.length, &span.scope)),
            crate::document::ContainerRoot::Element {
                names: &[b"txbxContent"],
                properties: None,
            },
        )
    }
}

/// A `w:txbxContent` element and the namespaces in scope before it.
#[derive(Clone, Debug)]
struct Span {
    start: u32,
    length: u32,
    scope: crate::namespace::NamespaceBindings,
}

fn parse_text_boxes(xml: &[u8]) -> Result<Vec<(TextBox, Vec<Span>)>> {
    let mut reader = NsReader::from_reader(xml);
    reader.config_mut().trim_text(false);
    let mut stack: Vec<ShapeBuilder> = Vec::new();
    let mut text_boxes = Vec::new();
    let mut total_text = 0usize;
    let mut depth = 0usize;
    let mut nodes = 0usize;
    let mut removed = crate::paragraph::Removed::default();
    let mut scopes = crate::namespace::NamespaceCapture::default();

    let origin = litchi_core::xml::ReaderOrigin::of(xml);
    loop {
        let at = reader.buffer_position();
        let decoder = reader.decoder();
        let event = reader
            .read_event()
            .map_err(|error| Error::Xml(error.to_string()))?;
        removed.observe(&event);
        let resolver = reader.resolver();
        let (namespace, event) = resolver.resolve_event(event);

        match event {
            Event::Start(element) => {
                depth = depth.checked_add(1).ok_or_else(|| limit("XML structure"))?;
                nodes = nodes.checked_add(1).ok_or_else(|| limit("XML structure"))?;
                if nodes > MAX_NODES || depth > MAX_DEPTH {
                    return Err(limit("XML structure"));
                }
                handle_element(
                    &namespace, &element, decoder, resolver, &removed, &mut stack, false,
                )?;
                if element.local_name().as_ref() == b"txbxContent"
                    && is_wordprocessing_namespace(&namespace)
                    && let Some(builder) = stack.last_mut()
                {
                    builder.stories.push(Span {
                        start: offset(origin.offset(at))?,
                        length: 0,
                        scope: scopes.capture(resolver)?,
                    });
                }
            },
            Event::Empty(element) => {
                nodes = nodes.checked_add(1).ok_or_else(|| limit("XML structure"))?;
                if nodes > MAX_NODES {
                    return Err(limit("XML structure"));
                }
                handle_element(
                    &namespace, &element, decoder, resolver, &removed, &mut stack, true,
                )?;
            },
            Event::Text(text) => {
                if let Some(builder) = stack.last_mut()
                    && builder.in_text
                {
                    let decoded = text
                        .xml_content(XmlVersion::Explicit1_0)
                        .map_err(|error| Error::Xml(error.to_string()))?;
                    let unescaped = quick_xml::escape::unescape(&decoded)
                        .map_err(|error| Error::Xml(error.to_string()))?;
                    builder.push_text(&unescaped, &mut total_text)?;
                }
            },
            Event::CData(text) => {
                if let Some(builder) = stack.last_mut()
                    && builder.in_text
                {
                    let decoded = text
                        .xml_content(XmlVersion::Explicit1_0)
                        .map_err(|error| Error::Xml(error.to_string()))?;
                    builder.push_text(&decoded, &mut total_text)?;
                }
            },
            Event::GeneralRef(reference) => {
                if let Some(builder) = stack.last_mut()
                    && builder.in_text
                {
                    let decoded = decode_xml_reference(&reference)?;
                    builder.push_text(&decoded, &mut total_text)?;
                }
            },
            Event::End(element) => {
                let local = element.local_name();
                let local = local.as_ref();
                if is_wordprocessing_namespace(&namespace) {
                    match local {
                        b"t" => {
                            if let Some(builder) = stack.last_mut() {
                                builder.in_text = false;
                            }
                        },
                        b"rPr" => {
                            if let Some(builder) = stack.last_mut() {
                                builder.in_run_properties = false;
                            }
                        },
                        b"r" => {
                            if let Some(builder) = stack.last_mut()
                                && let (Some(run), Some(paragraph)) =
                                    (builder.run.take(), builder.paragraph.as_mut())
                            {
                                paragraph.runs.push(run);
                            }
                        },
                        b"p" => {
                            if let Some(builder) = stack.last_mut()
                                && let Some(paragraph) = builder.paragraph.take()
                            {
                                builder.paragraphs.push(paragraph);
                            }
                        },
                        b"txbxContent" => {
                            if let Some(builder) = stack.last_mut() {
                                builder.in_content = false;
                                if let Some(story) = builder.stories.last_mut() {
                                    let end = offset(origin.offset(reader.buffer_position()))?;
                                    story.length = end - story.start;
                                }
                            }
                        },
                        b"drawing" | b"pict" => {
                            if let Some(mut builder) = stack.pop() {
                                let stories = std::mem::take(&mut builder.stories);
                                if let Some(text_box) = builder.finish() {
                                    if text_boxes.len() >= MAX_TEXT_BOXES {
                                        return Err(limit("text box count"));
                                    }
                                    text_boxes.push((text_box, stories));
                                }
                            }
                        },
                        _ => {},
                    }
                }
                depth = depth
                    .checked_sub(1)
                    .ok_or_else(|| invalid("invalid document XML nesting"))?;
            },
            Event::DocType(_) | Event::PI(_) => {
                return Err(invalid("DTDs and processing instructions are rejected"));
            },
            Event::Eof if depth != 0 || !stack.is_empty() => {
                return Err(invalid("unterminated document XML"));
            },
            Event::Eof => break,
            Event::Comment(_) | Event::Decl(_) => {},
        }
    }
    Ok(text_boxes)
}

fn offset(at: Option<usize>) -> Result<u32> {
    at.and_then(|at| u32::try_from(at).ok())
        .ok_or_else(|| limit("offset"))
}

/// Dispatch one element (start or empty) against the builder stack top.
///
/// `empty` distinguishes leaf handling: container elements (`drawing`,
/// `pict`, `txbxContent`, `p`, `r`) only open on the start form.
fn handle_element(
    namespace: &ResolveResult<'_>,
    element: &quick_xml::events::BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
    resolver: &quick_xml::name::NamespaceResolver,
    removed: &crate::paragraph::Removed,
    stack: &mut Vec<ShapeBuilder>,
    empty: bool,
) -> Result<()> {
    let name = element.name();
    let local = name.local_name();
    let local = local.as_ref();

    if is_wordprocessing_namespace(namespace) {
        match local {
            b"drawing" if !empty => stack.push(ShapeBuilder {
                anchor: TextBoxAnchor::Inline,
                ..ShapeBuilder::default()
            }),
            b"pict" if !empty => stack.push(ShapeBuilder {
                anchor: TextBoxAnchor::Vml,
                ..ShapeBuilder::default()
            }),
            b"txbxContent" if !empty => {
                if let Some(builder) = stack.last_mut() {
                    builder.in_content = true;
                    builder.has_story = true;
                }
            },
            b"p" if !empty => {
                if let Some(builder) = stack.last_mut()
                    && builder.in_content
                    && builder.paragraph.is_none()
                {
                    builder.paragraph = Some(TextBoxParagraph::default());
                }
            },
            b"r" if !empty => {
                if let Some(builder) = stack.last_mut()
                    && builder.paragraph.is_some()
                {
                    builder.run = Some(TextBoxRun::default());
                }
            },
            b"rPr" if !empty => {
                if let Some(builder) = stack.last_mut()
                    && builder.run.is_some()
                {
                    builder.in_run_properties = true;
                }
            },
            b"t" if !empty => {
                if let Some(builder) = stack.last_mut()
                    && builder.run.is_some()
                {
                    builder.in_text = true;
                }
            },
            b"sym" => {
                if let Some(builder) = stack.last_mut()
                    && let Some(run) = builder.run.as_mut()
                {
                    run.text.extend(removed.symbol(element));
                }
            },
            b"tab" | b"br" | b"cr" => {
                if let Some(builder) = stack.last_mut()
                    && let Some(run) = builder.run.as_mut()
                {
                    let character = if local == b"tab" { '\t' } else { '\n' };
                    run.text.push(character);
                }
            },
            b"b" | b"i" => {
                if let Some(builder) = stack.last_mut()
                    && builder.in_run_properties
                    && let Some(run) = builder.run.as_mut()
                {
                    let value = word_attribute_value(element, b"val", decoder, resolver)?.map_or(
                        Ok(true),
                        |value| {
                            parse_on_off(&value).map_err(|error| {
                                invalid(format!(
                                    "invalid WordprocessingML on/off value '{value}': {error}"
                                ))
                            })
                        },
                    )?;
                    if local == b"b" {
                        run.bold = Some(value);
                    } else {
                        run.italic = Some(value);
                    }
                }
            },
            b"u" => {
                if let Some(builder) = stack.last_mut()
                    && builder.in_run_properties
                    && let Some(run) = builder.run.as_mut()
                {
                    let underline = word_attribute_value(element, b"val", decoder, resolver)?
                        .map_or(Ok(TextUnderline::Single), |value| {
                            TextUnderline::from_wml(&value).map_err(|error| {
                                invalid(format!(
                                    "invalid WordprocessingML underline '{value}': {error}"
                                ))
                            })
                        })?;
                    run.underline = Some(underline);
                }
            },
            _ => {},
        }
    } else if is_namespace(namespace, WP_NAMESPACE) || is_namespace(namespace, STRICT_WP_NAMESPACE)
    {
        if let Some(builder) = stack.last_mut() {
            match local {
                b"inline" => builder.anchor = TextBoxAnchor::Inline,
                b"anchor" => builder.anchor = TextBoxAnchor::Floating,
                b"docPr" => {
                    builder.id = attribute(element, b"id", decoder)?.and_then(|v| v.parse().ok());
                    builder.name = attribute(element, b"name", decoder)?;
                },
                _ => {},
            }
        }
    } else if is_namespace(namespace, WPS_NAMESPACE) {
        if let Some(builder) = stack.last_mut() {
            match local {
                b"cNvSpPr" => {
                    // An explicitly marked text box may have no story until the first keystroke.
                    builder.has_story |= attribute(element, b"txBox", decoder)?
                        .is_some_and(|v| matches!(parse_bool(&v), Ok(true)));
                    if builder.id.is_none() {
                        builder.id =
                            attribute(element, b"id", decoder)?.and_then(|v| v.parse().ok());
                    }
                    if builder.name.is_none() {
                        builder.name = attribute(element, b"name", decoder)?;
                    }
                },
                b"txbx" | b"linkedTxbx" => builder.has_story = true,
                b"bodyPr" => parse_body_pr(builder, element, decoder)?,
                _ => {},
            }
        }
    } else if is_drawingml_name(namespace, name, local) {
        if let Some(builder) = stack.last_mut() {
            match local {
                b"prstGeom" => {
                    let preset = attribute(element, b"prst", decoder)?
                        .ok_or_else(|| invalid("DrawingML prstGeom is missing required prst"))?;
                    let token = xsd_token_atom(&preset).ok_or_else(|| {
                        invalid(format!("invalid DrawingML shape preset '{preset}'"))
                    })?;
                    builder.preset = Some(token.parse().map_err(|error| {
                        invalid(format!(
                            "invalid DrawingML shape preset '{preset}': {error}"
                        ))
                    })?);
                },
                b"noAutofit" => builder.body.autofit = TextBoxAutofit::None,
                b"spAutoFit" => builder.body.autofit = TextBoxAutofit::Shape,
                b"normAutofit" => builder.body.autofit = TextBoxAutofit::Normal,
                b"prstTxWarp" => {
                    let preset = attribute(element, b"prst", decoder)?
                        .ok_or_else(|| invalid("DrawingML prstTxWarp is missing required prst"))?;
                    let token = xsd_token_atom(&preset).ok_or_else(|| {
                        invalid(format!("invalid DrawingML text preset '{preset}'"))
                    })?;
                    builder.warp = Some(token.parse().map_err(|error| {
                        invalid(format!("invalid DrawingML text preset '{preset}': {error}"))
                    })?);
                },
                _ => {},
            }
        }
    } else if is_namespace(namespace, VML_NAMESPACE) {
        if let Some(builder) = stack.last_mut() {
            match local {
                b"textpath" => {
                    if attribute(element, b"on", decoder)?.is_some_and(|v| is_vml_on(&v)) {
                        builder.legacy_word_art = true;
                    }
                },
                b"shapetype" => {},
                _ => {
                    // The first VML shape-like element supplies the identity
                    // of a `w:pict` fallback (typically `v:shape` or `v:rect`).
                    if builder.name.is_none()
                        && builder.anchor == TextBoxAnchor::Vml
                        && let Some(id) = attribute(element, b"id", decoder)?
                    {
                        builder.name = Some(id);
                    }
                },
            }
        }
    } else if is_namespace(namespace, WORD_2010_NAMESPACE)
        && let Some(builder) = stack.last_mut()
        && builder.in_run_properties
    {
        match local {
            b"textFill" => builder.text_fill = true,
            b"textOutline" => builder.text_outline = true,
            b"textEffects" => builder.text_effects = true,
            _ => {},
        }
    }
    Ok(())
}

/// Parse the `wps:bodyPr` attributes into the builder's body properties.
fn parse_body_pr(
    builder: &mut ShapeBuilder,
    element: &quick_xml::events::BytesStart<'_>,
    decoder: quick_xml::encoding::Decoder,
) -> Result<()> {
    let body = &mut builder.body;
    if let Some(value) = attribute(element, b"lIns", decoder)? {
        body.insets.left = parse_text_value(&value, "left text inset")?;
    }
    if let Some(value) = attribute(element, b"tIns", decoder)? {
        body.insets.top = parse_text_value(&value, "top text inset")?;
    }
    if let Some(value) = attribute(element, b"rIns", decoder)? {
        body.insets.right = parse_text_value(&value, "right text inset")?;
    }
    if let Some(value) = attribute(element, b"bIns", decoder)? {
        body.insets.bottom = parse_text_value(&value, "bottom text inset")?;
    }
    if let Some(value) = attribute(element, b"anchor", decoder)? {
        body.vertical_anchor = parse_text_value(&value, "text anchor")?;
    }
    if let Some(value) = attribute(element, b"anchorCtr", decoder)? {
        body.anchor_center = parse_dml_bool(&value, "anchorCtr")?;
    }
    if let Some(value) = attribute(element, b"vert", decoder)? {
        body.direction = parse_text_value(&value, "text direction")?;
    }
    if let Some(value) = attribute(element, b"wrap", decoder)? {
        body.wrap = parse_text_value(&value, "text wrap")?;
    }
    if let Some(value) = attribute(element, b"numCol", decoder)? {
        body.column_count = parse_text_value(&value, "text column count")?;
    }
    if let Some(value) = attribute(element, b"spcFirstLastPara", decoder)? {
        body.space_first_last_paragraph = parse_dml_bool(&value, "spcFirstLastPara")?;
    }
    if let Some(value) = attribute(element, b"fromWordArt", decoder)? {
        builder.from_word_art = parse_dml_bool(&value, "fromWordArt")?;
    }
    Ok(())
}

/// Legacy VML truth spelling used only by the inert fallback detector.
fn is_vml_on(value: &str) -> bool {
    matches!(value, "1" | "true" | "on")
}

fn parse_dml_bool(value: &str, attribute: &str) -> Result<bool> {
    parse_bool(value).map_err(|error| {
        invalid(format!(
            "invalid DrawingML {attribute} boolean '{value}': {error}"
        ))
    })
}

fn parse_text_value<T>(value: &str, domain: &str) -> Result<T>
where
    T: std::str::FromStr,
    T::Err: std::fmt::Display,
{
    value
        .parse()
        .map_err(|error| invalid(format!("invalid DrawingML {domain} '{value}': {error}")))
}

fn is_namespace(namespace: &ResolveResult<'_>, uri: &[u8]) -> bool {
    matches!(namespace, ResolveResult::Bound(Namespace(value)) if *value == uri)
}

fn attribute(
    element: &quick_xml::events::BytesStart<'_>,
    name: &[u8],
    decoder: quick_xml::encoding::Decoder,
) -> Result<Option<String>> {
    Ok(unqualified_attribute_value(element, name, decoder)?)
}

fn invalid(message: impl Into<String>) -> Error {
    Error::InvalidFormat(message.into())
}

fn limit(label: &str) -> Error {
    invalid(format!("DOCX text box {label} limit exceeded"))
}

#[cfg(test)]
mod tests;

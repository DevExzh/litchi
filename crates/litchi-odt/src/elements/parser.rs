//! Generic ODF document parser.
//!
//! This module provides a generic parser for ODF document elements that works across
//! all ODF formats (ODT, ODS, ODP). It parses elements (paragraphs, tables, lists, etc.)
//! in the order they appear in the document, preserving the document structure.
//!
//! For format-specific parsing (e.g., ODT track changes, ODP animations), see the
//! format-specific parsers in `odt/parser.rs`, `ods/parser.rs`, etc.

use crate::elements::element::{ElementBase, try_owned_string, try_prefixed_name};
use crate::elements::table::Table;
use crate::elements::text::{Heading, List, ListLabel, Numbering, Paragraph};
use litchi_core::{Error, Result};
use quick_xml::XmlVersion;
use quick_xml::events::{BytesRef, BytesStart, Event};
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::reader::NsReader;
use std::borrow::Cow;

const TEXT_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const TABLE_NAMESPACE: &[u8] = b"urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const XLINK_NAMESPACE: &[u8] = b"http://www.w3.org/1999/xlink";
const XML_NAMESPACE: &[u8] = b"http://www.w3.org/XML/1998/namespace";
const MAX_DOCUMENT_DEPTH: usize = 4_096;

fn try_push<T>(items: &mut Vec<T>, value: T, resource: &'static str) -> Result<()> {
    items
        .try_reserve(1)
        .map_err(|source| Error::Allocation { resource, source })?;
    items.push(value);
    Ok(())
}

fn reserve_slot(elements: &mut Vec<Option<OrderElement>>, slots: &mut Vec<usize>) -> Result<()> {
    try_push(slots, elements.len(), "ODT ordered-element slot stack")?;
    try_push(elements, None, "ODT ordered-element projection")
}

fn fill_slot(
    elements: &mut [Option<OrderElement>],
    slots: &mut Vec<usize>,
    element: OrderElement,
) -> Result<()> {
    let slot = slots
        .pop()
        .and_then(|slot| elements.get_mut(slot))
        .ok_or_else(|| Error::InvalidFormat("ODF element projection lost its slot".to_string()))?;
    *slot = Some(element);
    Ok(())
}

/// Represents a document element in its original position
#[derive(Debug, Clone)]
pub enum OrderElement {
    /// A paragraph or heading element
    Paragraph(Paragraph),
    /// A `text:numbered-paragraph` element with explicit list numbering
    NumberedParagraph(super::text::NumberedParagraph),
    /// A heading element (for separate access)
    Heading(Heading),
    /// A table element
    Table(Table),
    /// A list element (currently parsed but not exposed in unified API)
    #[allow(dead_code)] // Parsed but not yet exposed in all APIs
    List(List),
}

/// Generic ODF document parser for parsing elements across all ODF formats.
///
/// This parser provides functionality that is common to all ODF document types
/// (text documents, spreadsheets, presentations). It handles the core document
/// structure elements like paragraphs, tables, headings, and lists.
///
/// For format-specific features, use the specialized parsers:
/// - `crate::parser::Parser` for ODT-specific features (track changes, comments, sections)
/// - `OdsParser` for ODS-specific features (cell formulas, named ranges)
/// - `OdpParser` for ODP-specific features (slide transitions, animations)
pub struct Parser;

impl Parser {
    /// Parse all document elements from XML content in document order.
    ///
    /// This function reads through the XML content once and extracts all major
    /// document elements (paragraphs, headings, tables, lists) in the order they appear.
    ///
    /// Footnotes and endnotes: inside a top-level paragraph or heading, the
    /// note citation is left out of the paragraph text and the paragraphs of
    /// the note body follow the carrying paragraph as elements of their own.
    /// Inside a list item or table cell, where the element tree is kept for
    /// saving edits, the note stays in place, so the item or cell text still
    /// contains the citation and the note body.
    ///
    /// # Arguments
    ///
    /// * `xml_content` - The XML content to parse (typically from content.xml)
    ///
    /// # Returns
    ///
    /// A vector of `OrderElement` in the order they appear in the document.
    ///
    /// # Example
    ///
    /// ```no_run
    /// use litchi_odt::elements::parser::Parser;
    ///
    /// let xml = r#"<office:text>
    ///     <text:p>First paragraph</text:p>
    ///     <table:table><table:table-row><table:table-cell><text:p>Cell</text:p></table:table-cell></table:table-row></table:table>
    ///     <text:p>Second paragraph</text:p>
    /// </office:text>"#;
    ///
    /// let elements = Parser::parse_elements_in_order(xml).unwrap();
    /// assert_eq!(elements.len(), 3);
    /// ```
    pub fn parse_elements_in_order(xml_content: &str) -> Result<Vec<OrderElement>> {
        let elements = Self::ordered(xml_content, None, false, None)?;
        let completed = elements.iter().filter(|element| element.is_some()).count();
        let mut output = Vec::new();
        output
            .try_reserve_exact(completed)
            .map_err(|source| Error::Allocation {
                resource: "ODT ordered-element projection",
                source,
            })?;
        output.extend(elements.into_iter().flatten());
        Ok(output)
    }

    // A display projection expands lists into their flow of paragraphs.
    // Keep the editable projection's nested list trees intact.
    pub(crate) fn ordered(
        xml_content: &str,
        mut display: Option<(&mut Numbering<'_>, &mut Vec<(usize, ListLabel)>)>,
        flatten_nested_tables: bool,
        mut anchors: Option<&mut Vec<(usize, usize)>>,
    ) -> Result<Vec<Option<OrderElement>>> {
        let mut frames = super::text::FrameText::default();
        let mut block = 0;
        let mut label_bytes = 0usize;
        let mut reader = NsReader::from_str(xml_content);
        reader.config_mut().expand_empty_elements = true;
        let mut elements: Vec<Option<OrderElement>> = Vec::new();

        // Stack to track nested elements
        let mut element_stack: Vec<super::element::Element> = Vec::new();
        // Depth tracking to avoid parsing nested elements when inside a parent element
        let mut table_depth = 0;
        let mut cell = CellProjection::default();
        let mut list_depth = 0;
        let mut expanded = 0usize;
        let mut document_depth = 0usize;
        // Whether each open start tag pushed an entry onto `element_stack`, so
        // that its end tag pops exactly that entry.
        let mut pushed: Vec<bool> = Vec::new();
        // Output slots reserved when a top-level element starts, so that a
        // paragraph nested in another one (a note body or a text box) follows
        // the paragraph that carries it.
        let mut slots: Vec<usize> = Vec::new();
        // Depth inside a note citation, whose number is not running text.
        let mut citation_depth = 0usize;
        // Whether each open start tag is a non-text child of a paragraph, such
        // as a drawing shape or form control anchored in it. Indentation
        // between such a child's own children is markup layout, not paragraph
        // text.
        let mut foreign: Vec<bool> = Vec::new();

        loop {
            let event = reader.read_event().map_err(|error| {
                Error::InvalidFormat(format!("invalid ODF document XML: {error}"))
            })?;
            let (namespace, event) = reader.resolver().resolve_event(event);
            match event {
                Event::Start(ref e) => {
                    // Display blocks omit review history even without image anchors.
                    if flatten_nested_tables {
                        use super::xml::{DRAW_NAMESPACE, OFFICE_NAMESPACE, is_bound};
                        let name = e.local_name();
                        let skip = match name.as_ref() {
                            b"tracked-changes" => is_bound(&namespace, TEXT_NAMESPACE),
                            b"binary-data" if anchors.is_some() => {
                                is_bound(&namespace, OFFICE_NAMESPACE)
                            },
                            b"title" | b"desc" if anchors.is_some() => {
                                is_bound(&namespace, litchi_odf_common::namespace::SVGNS.as_bytes())
                            },
                            _ => false,
                        };
                        if skip {
                            reader
                                .read_to_end(e.name())
                                .map_err(|error| Error::InvalidFormat(error.to_string()))?;
                            continue;
                        }
                        if let Some(anchors) = &mut anchors
                            && name.as_ref() == b"image"
                            && is_bound(&namespace, DRAW_NAMESPACE)
                        {
                            let at = crate::core::private::XmlOffsets::new(xml_content)
                                .position(reader.buffer_position())?;
                            // The innermost reserved output slot owns the image, even
                            // when a text box reserves paragraphs inside a paragraph.
                            try_push(
                                anchors,
                                (slots.last().copied().unwrap_or(usize::MAX), at),
                                "ODT picture anchors",
                            )?;
                        }
                    }
                    document_depth = document_depth.checked_add(1).ok_or_else(|| {
                        Error::InvalidFormat("ODF document nesting depth overflow".to_string())
                    })?;
                    if document_depth > MAX_DOCUMENT_DEPTH {
                        return Err(Error::InvalidFormat(format!(
                            "ODF document nesting exceeds {MAX_DOCUMENT_DEPTH} levels"
                        )));
                    }
                    if citation_depth > 0 {
                        citation_depth += 1;
                        try_push(&mut pushed, false, "ODT ordered-element push stack")?;
                        try_push(&mut foreign, false, "ODT ordered-element shape stack")?;
                        continue;
                    }
                    if (display.is_some() || cell.depth != 0)
                        && matches!(e.local_name().as_ref(), b"frame" | b"text-box")
                        && super::xml::is_bound(&namespace, super::xml::DRAW_NAMESPACE)
                    {
                        if e.local_name().as_ref() == b"text-box"
                            && let Some((numbering, _)) = &mut display
                        {
                            numbering.enter_story(document_depth);
                        }
                        if cell.depth != 0 {
                            cell.suspend(document_depth, true)?;
                        } else {
                            frames.enter(e, document_depth, element_stack.len());
                        }
                    }
                    let name = e.name();
                    let tag = canonical_element_name(&namespace, name.as_ref())?;
                    let tag_name = tag.as_ref();
                    let row_container = table_depth == 1
                        && flatten_nested_tables
                        && matches!(
                            tag_name,
                            "table:table-header-rows"
                                | "table:table-rows"
                                | "table:table-row-group"
                        )
                        && super::xml::is_bound(&namespace, TABLE_NAMESPACE);
                    let mut cell_label = None;
                    if let Some((numbering, labels)) = &mut display
                        && tag_name.starts_with("text:")
                    {
                        if let Some(label) = numbering.start(&reader, e, document_depth, block) {
                            label_bytes = label_bytes.saturating_add(label.text.len());
                            if label_bytes <= crate::elements::text::MAX_TEXT_BYTES {
                                if table_depth == 0 {
                                    try_push(
                                        labels,
                                        (elements.len(), label),
                                        "ODT display labels",
                                    )?;
                                } else {
                                    cell_label = Some(label.prefix());
                                }
                            }
                        }
                        if matches!(tag_name, "text:p" | "text:h") {
                            block += 1;
                        }
                    }
                    if flatten_nested_tables && table_depth > 0 {
                        if table_depth == 1 && tag_name == "table:table-cell" {
                            cell.begin(document_depth);
                        } else if cell.depth != 0 {
                            cell.start(
                                &reader,
                                e,
                                tag_name,
                                cell_label.as_deref(),
                                document_depth,
                            )?;
                        }
                    }
                    let stack_len = element_stack.len();
                    let mut opens_foreign = false;

                    match tag_name {
                        "text:list" | "text:numbered-paragraph" if display.is_some() => {
                            expanded += 1
                        },
                        "text:p" if table_depth == 0 && list_depth == 0 => {
                            // Start a paragraph outside of tables and lists
                            let mut element = super::element::Element::try_new(tag_name)?;

                            copy_attributes(&reader, e, &mut element)?;

                            try_push(
                                &mut element_stack,
                                element,
                                "ODT ordered-element parser stack",
                            )?;
                            reserve_slot(&mut elements, &mut slots)?;
                        },
                        "text:numbered-paragraph" if table_depth == 0 && list_depth == 0 => {
                            // Start a numbered paragraph outside of tables and lists
                            let mut element = super::element::Element::try_new(tag_name)?;

                            copy_attributes(&reader, e, &mut element)?;

                            try_push(
                                &mut element_stack,
                                element,
                                "ODT ordered-element parser stack",
                            )?;
                            reserve_slot(&mut elements, &mut slots)?;
                        },
                        "text:h" if table_depth == 0 && list_depth == 0 => {
                            // Start a heading outside of tables and lists
                            let mut element = super::element::Element::try_new(tag_name)?;

                            copy_attributes(&reader, e, &mut element)?;

                            try_push(
                                &mut element_stack,
                                element,
                                "ODT ordered-element parser stack",
                            )?;
                            reserve_slot(&mut elements, &mut slots)?;
                        },
                        "table:table" if table_depth == 0 => {
                            // Start a table
                            table_depth += 1;
                            let mut element = super::element::Element::try_new(tag_name)?;

                            copy_attributes(&reader, e, &mut element)?;

                            try_push(
                                &mut element_stack,
                                element,
                                "ODT ordered-element parser stack",
                            )?;
                            reserve_slot(&mut elements, &mut slots)?;
                        },
                        "table:table" => {
                            table_depth += 1;
                        },
                        "text:list" if list_depth == 0 && table_depth == 0 => {
                            // Start a list outside of tables
                            list_depth += 1;
                            let mut element = super::element::Element::try_new(tag_name)?;

                            copy_attributes(&reader, e, &mut element)?;

                            try_push(
                                &mut element_stack,
                                element,
                                "ODT ordered-element parser stack",
                            )?;
                            reserve_slot(&mut elements, &mut slots)?;
                        },
                        "text:list" => {
                            // Nested list
                            list_depth += 1;
                        },
                        _ if table_depth == 0
                            && matches!(
                                element_stack.first().map(ElementBase::tag_name),
                                Some("text:p" | "text:h" | "text:numbered-paragraph")
                            ) =>
                        {
                            if tag_name == "text:note-citation" {
                                // The citation number is an inline marker, not
                                // part of the sentence; keep it out of the
                                // paragraph text so it never joins a word.
                                citation_depth = 1;
                            } else if let Some(element) = element_stack.last_mut() {
                                opens_foreign = !tag_name.starts_with("text:");
                                append_text_control(&reader, tag_name, e, element)?;
                            }
                        },
                        // Display rows belong to the table in source order, including
                        // rows in nested groups. Validate wrapper attributes as usual
                        // but leave the table on top of the element stack. A table
                        // inside a cell is handled by the cell projection instead.
                        _ if row_container
                            && element_stack
                                .last()
                                .is_some_and(|e| e.tag_name() == "table:table") =>
                        {
                            let mut wrapper = super::element::Element::try_new(tag_name)?;
                            copy_attributes(&reader, e, &mut wrapper)?;
                        },
                        // Display cells use the ordered paragraphs above. Check
                        // attributes without also building an inline element tree.
                        _ if cell.depth != 0 && document_depth > cell.depth => {
                            if table_depth == 1 && !e.attributes_raw().is_empty() {
                                let mut child = super::element::Element::try_new(tag_name)?;
                                copy_attributes(&reader, e, &mut child)?;
                            }
                        },
                        // Handle nested elements within tracked elements
                        _ if !element_stack.is_empty() && table_depth <= 1 && list_depth <= 1 => {
                            let mut element = super::element::Element::try_new(tag_name)?;

                            copy_attributes(&reader, e, &mut element)?;
                            try_push(
                                &mut element_stack,
                                element,
                                "ODT ordered-element parser stack",
                            )?;
                        },
                        _ => {},
                    }
                    try_push(
                        &mut pushed,
                        element_stack.len() > stack_len,
                        "ODT ordered-element push stack",
                    )?;
                    try_push(
                        &mut foreign,
                        opens_foreign,
                        "ODT ordered-element shape stack",
                    )?;
                },
                Event::Text(_) | Event::GeneralRef(_) | Event::CData(_)
                    if cell.depth == 0 && frames.hidden(element_stack.len()) => {},
                Event::Text(ref t) if citation_depth == 0 => {
                    // Add text content to the current element
                    if let Some(element) = element_stack.last_mut() {
                        let text = t.xml_content(XmlVersion::Explicit1_0).map_err(|error| {
                            Error::InvalidFormat(format!("invalid ODF element text: {error}"))
                        })?;
                        let layout = foreign.last() == Some(&true)
                            && text.bytes().all(|byte| byte.is_ascii_whitespace());
                        if !layout {
                            if cell.depth != 0 {
                                cell.append(&text)?;
                            } else if table_depth <= 1 || !flatten_nested_tables {
                                element.try_append_text(&text, "ODT ordered-element text")?;
                            }
                        }
                    }
                },
                Event::CData(ref value) if citation_depth == 0 => {
                    if let Some(element) = element_stack.last_mut() {
                        let text = value
                            .xml_content(XmlVersion::Explicit1_0)
                            .map_err(|error| {
                                Error::InvalidFormat(format!("invalid ODF element CDATA: {error}"))
                            })?;
                        if cell.depth != 0 {
                            cell.append(&text)?;
                        } else if table_depth <= 1 || !flatten_nested_tables {
                            element.try_append_text(&text, "ODT ordered-element CDATA")?;
                        }
                    }
                },
                Event::GeneralRef(ref reference) if citation_depth == 0 => {
                    if let Some(element) = element_stack.last_mut() {
                        let text = decode_reference(reference)?;
                        if cell.depth != 0 {
                            cell.append(&text)?;
                        } else if table_depth <= 1 || !flatten_nested_tables {
                            element.try_append_text(&text, "ODT ordered-element reference")?;
                        }
                    }
                },
                Event::End(ref e) => {
                    frames.end(document_depth);
                    if cell.depth != 0 {
                        cell.end(document_depth)?;
                    }
                    if let Some((numbering, _)) = &mut display {
                        numbering.end(document_depth);
                    }
                    document_depth = document_depth.checked_sub(1).ok_or_else(|| {
                        Error::InvalidFormat("ODF document element stack underflow".to_string())
                    })?;
                    let was_pushed = pushed.pop().unwrap_or(false);
                    foreign.pop();
                    if citation_depth > 0 {
                        citation_depth -= 1;
                        continue;
                    }
                    let name = e.name();
                    let tag = canonical_element_name(&namespace, name.as_ref())?;
                    let tag_name = tag.as_ref();

                    match tag_name {
                        "text:list" | "text:numbered-paragraph" if display.is_some() => {
                            expanded -= 1
                        },
                        "text:p" if table_depth == 0 && list_depth == 0 => {
                            // Complete a top-level paragraph
                            let element = element_stack.pop().ok_or_else(|| {
                                Error::InvalidFormat(
                                    "ODF paragraph end has no projected start".to_string(),
                                )
                            })?;
                            if element.tag_name() != "text:p" {
                                return Err(Error::InvalidFormat(
                                    "ODF paragraph projection stack mismatch".to_string(),
                                ));
                            }
                            let para = Paragraph::from_element(element)?;
                            fill_slot(&mut elements, &mut slots, OrderElement::Paragraph(para))?;
                        },
                        "text:numbered-paragraph" if table_depth == 0 && list_depth == 0 => {
                            // Complete a top-level numbered paragraph
                            let element = element_stack.pop().ok_or_else(|| {
                                Error::InvalidFormat(
                                    "ODF numbered paragraph end has no projected start".to_string(),
                                )
                            })?;
                            if element.tag_name() != "text:numbered-paragraph" {
                                return Err(Error::InvalidFormat(
                                    "ODF numbered paragraph projection stack mismatch".to_string(),
                                ));
                            }
                            let para = super::text::NumberedParagraph::from_element(element)?;
                            fill_slot(
                                &mut elements,
                                &mut slots,
                                OrderElement::NumberedParagraph(para),
                            )?;
                        },
                        "text:h" if table_depth == 0 && list_depth == 0 => {
                            // Complete a top-level heading
                            let element = element_stack.pop().ok_or_else(|| {
                                Error::InvalidFormat(
                                    "ODF heading end has no projected start".to_string(),
                                )
                            })?;
                            if element.tag_name() != "text:h" {
                                return Err(Error::InvalidFormat(
                                    "ODF heading projection stack mismatch".to_string(),
                                ));
                            }
                            let heading = Heading::from_element(element)?;
                            // A heading in an expanded list still has a usable
                            // paragraph when its outline exceeds ATX heading levels.
                            let block = if expanded != 0 && !matches!(heading.level(), Some(1..=6))
                            {
                                OrderElement::Paragraph(heading.try_into_paragraph()?)
                            } else {
                                OrderElement::Heading(heading)
                            };
                            fill_slot(&mut elements, &mut slots, block)?;
                        },
                        "table:table" if table_depth == 1 => {
                            // Complete a top-level table
                            table_depth -= 1;
                            let element = element_stack.pop().ok_or_else(|| {
                                Error::InvalidFormat(
                                    "ODF table end has no projected start".to_string(),
                                )
                            })?;
                            if element.tag_name() != "table:table" {
                                return Err(Error::InvalidFormat(
                                    "ODF table projection stack mismatch".to_string(),
                                ));
                            }
                            let table = Table::from_element(element)?;
                            fill_slot(&mut elements, &mut slots, OrderElement::Table(table))?;
                        },
                        "table:table" => {
                            table_depth -= 1;
                        },
                        "text:list" if list_depth == 1 && table_depth == 0 => {
                            // Complete a top-level list
                            list_depth -= 1;
                            let element = element_stack.pop().ok_or_else(|| {
                                Error::InvalidFormat(
                                    "ODF list end has no projected start".to_string(),
                                )
                            })?;
                            if element.tag_name() != "text:list" {
                                return Err(Error::InvalidFormat(
                                    "ODF list projection stack mismatch".to_string(),
                                ));
                            }
                            let list = List::from_element(element)?;
                            fill_slot(&mut elements, &mut slots, OrderElement::List(list))?;
                        },
                        "text:list" => {
                            list_depth -= 1;
                        },
                        _ if was_pushed && !element_stack.is_empty() => {
                            // Pop nested element and add to parent
                            if element_stack.len() > 1 {
                                let mut child_element = element_stack.pop().ok_or_else(|| {
                                    Error::InvalidFormat(
                                        "ODF element parser lost a nested element".to_string(),
                                    )
                                })?;
                                if cell.depth == document_depth + 1
                                    && tag_name == "table:table-cell"
                                {
                                    cell.finish(&mut child_element)?;
                                }
                                if let Some(parent_element) = element_stack.last_mut() {
                                    parent_element.try_add_child(
                                        child_element,
                                        "ODT ordered-element child projection",
                                    )?;
                                }
                            } else {
                                // Single element on stack, check if it should be completed
                                if let Some(element) = element_stack.last()
                                    && element.tag_name() == tag_name
                                {
                                    element_stack.pop();
                                }
                            }
                        },
                        _ => {
                            // Ignore end tags when stack is empty or doesn't match
                        },
                    }
                },
                Event::Eof => break,
                _ => {},
            }
        }

        if document_depth != 0 || !element_stack.is_empty() || table_depth != 0 || list_depth != 0 {
            return Err(Error::InvalidFormat(
                "incomplete ODF document element structure".to_string(),
            ));
        }
        // Display consumers take these slots directly. The index of each
        // slot also identifies its optional list label.
        Ok(elements)
    }

    /// Parse only paragraphs and headings in order.
    ///
    /// This is a convenience method that filters out only text elements.
    #[allow(dead_code)] // Library API for specialized parsing
    pub fn parse_text_elements_in_order(xml_content: &str) -> Result<Vec<Paragraph>> {
        let elements = Self::parse_elements_in_order(xml_content)?;
        let mut paragraphs = Vec::new();

        for element in elements {
            match element {
                OrderElement::Paragraph(para) => {
                    try_push(&mut paragraphs, para, "ODT paragraph projection")?;
                },
                OrderElement::Heading(heading) => {
                    let para = heading.try_into_paragraph()?;
                    try_push(&mut paragraphs, para, "ODT paragraph projection")?;
                },
                _ => {},
            }
        }

        Ok(paragraphs)
    }

    /// Parse only tables in order.
    ///
    /// This is a convenience method that filters out only table elements.
    #[allow(dead_code)] // Library API for specialized parsing
    pub fn parse_tables_in_order(xml_content: &str) -> Result<Vec<Table>> {
        let elements = Self::parse_elements_in_order(xml_content)?;
        let mut tables = Vec::new();

        for element in elements {
            if let OrderElement::Table(table) = element {
                try_push(&mut tables, table, "ODT table projection")?;
            }
        }

        Ok(tables)
    }
}

// Reserve paragraphs in source order, including those in anchored stories.
// A note or frame suspends the host until its closing tag, so the host suffix
// stays in its original paragraph even when inner markup builds no elements.
#[derive(Default)]
struct CellProjection {
    depth: usize,
    paragraphs: Vec<CellParagraph>,
    // A logical scope has a paragraph index or hides non-paragraph content
    // such as a citation, a drawing description or indentation.
    scopes: Vec<(usize, Option<usize>)>,
    repeats: Vec<NestedRepeat>,
    // Document-wide limit for text synthesized from controls and repeats.
    expanded: usize,
}

struct NestedRepeat {
    depth: usize,
    start: usize,
    copies: usize,
}

#[derive(Default)]
struct CellParagraph {
    text: String,
    frame_anchor: bool,
    explicit_spacing: bool,
}

impl CellParagraph {
    fn append(&mut self, value: &str) -> Result<()> {
        self.text
            .try_reserve(value.len())
            .map_err(|source| Error::Allocation {
                resource: "ODT nested cell text",
                source,
            })?;
        self.text.push_str(value);
        Ok(())
    }

    fn indentation_only(&self) -> bool {
        self.frame_anchor
            && !self.explicit_spacing
            && self
                .text
                .bytes()
                .all(|b| matches!(b, b' ' | b'\t' | b'\n' | b'\r'))
    }
}

impl CellProjection {
    fn begin(&mut self, depth: usize) {
        self.depth = depth;
        self.paragraphs.clear();
        self.scopes.clear();
        self.repeats.clear();
    }

    fn current(&mut self) -> Option<&mut CellParagraph> {
        let i = self.scopes.last()?.1?;
        self.paragraphs.get_mut(i)
    }

    fn append(&mut self, text: &str) -> Result<()> {
        if let Some(paragraph) = self.current() {
            paragraph.append(text)?;
        }
        Ok(())
    }

    fn suspend(&mut self, depth: usize, frame: bool) -> Result<()> {
        if frame && let Some(host) = self.current() {
            host.frame_anchor = true;
        }
        try_push(&mut self.scopes, (depth, None), "ODT embedded cell story")
    }

    fn start(
        &mut self,
        reader: &NsReader<&[u8]>,
        e: &BytesStart<'_>,
        tag: &str,
        label: Option<&str>,
        depth: usize,
    ) -> Result<()> {
        match tag {
            "table:table" | "text:note" => self.suspend(depth, false)?,
            "table:table-row" | "table:table-cell" => {
                let attr = if tag == "table:table-row" {
                    b"number-rows-repeated".as_slice()
                } else {
                    b"number-columns-repeated".as_slice()
                };
                if let Ok(Some(value)) = super::xml::namespaced_attribute(
                    reader,
                    e,
                    TABLE_NAMESPACE,
                    attr,
                    "nested table",
                ) && let Ok(count @ 2..=1_000_000) = value.trim().parse::<usize>()
                {
                    try_push(
                        &mut self.repeats,
                        NestedRepeat {
                            depth,
                            start: self.paragraphs.len(),
                            copies: count - 1,
                        },
                        "ODT nested table repeats",
                    )?;
                }
            },
            "text:p" | "text:h" => {
                let mut paragraph = CellParagraph::default();
                if let Some(prefix) = label {
                    paragraph.append(prefix)?;
                }
                let index = self.paragraphs.len();
                try_push(&mut self.paragraphs, paragraph, "ODT cell paragraphs")?;
                try_push(
                    &mut self.scopes,
                    (depth, Some(index)),
                    "ODT cell paragraph scope",
                )?;
            },
            "text:line-break" | "text:tab" => {
                if let Some(paragraph) = self.current() {
                    paragraph.explicit_spacing = true;
                    paragraph.append(if tag == "text:tab" { "\t" } else { "\n" })?;
                }
            },
            "text:s" => {
                if let Ok(count) = super::text::text_space_count(reader, e)
                    && let count @ 1..=1_000_000 = count.unwrap_or(1)
                    && count <= super::text::MAX_TEXT_BYTES - self.expanded
                    && let Some(paragraph) = self.current()
                {
                    paragraph.explicit_spacing = true;
                    paragraph
                        .text
                        .try_reserve(count)
                        .map_err(|source| Error::Allocation {
                            resource: "ODT cell spaces",
                            source,
                        })?;
                    paragraph.text.extend(std::iter::repeat_n(' ', count));
                    self.expanded += count;
                }
            },
            _ => {},
        }
        Ok(())
    }

    fn end(&mut self, depth: usize) -> Result<()> {
        if self.scopes.last().is_some_and(|&(d, _)| d == depth) {
            self.scopes.pop();
        }
        // Finish the innermost repetition first so a repeated row includes
        // all copies of its cells, without copying their element trees.
        if let Some(repeat) = self.repeats.pop_if(|r| r.depth == depth)
            && let Some(mut group) = self.take_paragraphs(repeat.start)?
        {
            let len = group.text.len();
            let extra = len.saturating_add(1).saturating_mul(repeat.copies);
            if extra <= super::text::MAX_TEXT_BYTES - self.expanded {
                group
                    .text
                    .try_reserve(extra)
                    .map_err(|source| Error::Allocation {
                        resource: "ODT nested table text",
                        source,
                    })?;
                for _ in 0..repeat.copies {
                    group.text.push('\n');
                    group.text.extend_from_within(..len);
                }
                self.expanded += extra;
            }
            self.paragraphs.push(group);
        }
        Ok(())
    }

    fn take_paragraphs(&mut self, start: usize) -> Result<Option<CellParagraph>> {
        let mut paragraphs = self
            .paragraphs
            .drain(start..)
            .filter(|p| !p.indentation_only());
        let Some(mut first) = paragraphs.next() else {
            return Ok(None);
        };
        first.frame_anchor = false;
        for paragraph in paragraphs {
            first.append("\n")?;
            first.append(&paragraph.text)?;
        }
        Ok(Some(first))
    }

    fn finish(&mut self, element: &mut super::element::Element) -> Result<()> {
        self.depth = 0;
        element.flattened_cell = true;
        if let Some(paragraph) = self.take_paragraphs(0)? {
            element.set_text_owned(paragraph.text);
        }
        Ok(())
    }
}

// Most documents already spell the canonical names. Only aliases and
// default namespaces need a freshly prefixed name.
pub(crate) fn canonical_element_name<'a>(
    namespace: &ResolveResult<'_>,
    qualified_name: &'a [u8],
) -> Result<Cow<'a, str>> {
    let name = std::str::from_utf8(qualified_name)
        .map_err(|_| Error::InvalidFormat("non-UTF-8 ODF element name".to_string()))?;
    let prefix = match namespace {
        ResolveResult::Bound(Namespace(uri)) if *uri == TEXT_NAMESPACE => "text",
        ResolveResult::Bound(Namespace(uri)) if *uri == TABLE_NAMESPACE => "table",
        ResolveResult::Bound(_) | ResolveResult::Unbound => return Ok(Cow::Borrowed(name)),
        ResolveResult::Unknown(prefix) => {
            return Err(Error::InvalidFormat(format!(
                "unknown ODF element namespace prefix '{}'",
                String::from_utf8_lossy(prefix)
            )));
        },
    };
    let local = match name.split_once(':') {
        Some((actual, _)) if actual == prefix => return Ok(Cow::Borrowed(name)),
        Some((_, local)) => local,
        None => name,
    };
    try_prefixed_name(prefix, local, "ODT element name").map(Cow::Owned)
}

fn copy_attributes(
    reader: &NsReader<&[u8]>,
    source: &BytesStart<'_>,
    element: &mut super::element::Element,
) -> Result<()> {
    for attribute in source.attributes() {
        let attribute = attribute
            .map_err(|error| Error::InvalidFormat(format!("invalid ODF attribute: {error}")))?;
        if attribute.key.as_ref() == b"xmlns" || attribute.key.as_ref().starts_with(b"xmlns:") {
            continue;
        }
        let (namespace, local_name) = reader.resolver().resolve_attribute(attribute.key);
        let local_name = std::str::from_utf8(local_name.as_ref())
            .map_err(|_error| Error::InvalidFormat("non-UTF-8 ODF attribute name".to_string()))?;
        let name = match namespace {
            ResolveResult::Bound(Namespace(uri)) if uri == TEXT_NAMESPACE => {
                try_prefixed_name("text", local_name, "ODT attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == TABLE_NAMESPACE => {
                try_prefixed_name("table", local_name, "ODT attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == XLINK_NAMESPACE => {
                try_prefixed_name("xlink", local_name, "ODT attribute name")?
            },
            ResolveResult::Bound(Namespace(uri)) if uri == XML_NAMESPACE => {
                try_prefixed_name("xml", local_name, "ODT attribute name")?
            },
            ResolveResult::Bound(_) | ResolveResult::Unbound => {
                std::str::from_utf8(attribute.key.as_ref())
                    .map_err(|_error| {
                        Error::InvalidFormat("non-UTF-8 ODF attribute name".to_string())
                    })
                    .and_then(|name| try_owned_string(name, "ODT attribute name"))?
            },
            ResolveResult::Unknown(prefix) => {
                return Err(Error::InvalidFormat(format!(
                    "unknown ODF attribute namespace prefix '{}'",
                    String::from_utf8_lossy(&prefix)
                )));
            },
        };
        let value = attribute
            .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
            .map_err(|error| {
                Error::InvalidFormat(format!("invalid ODF attribute value: {error}"))
            })?;
        if element.has_attribute(&name) {
            return Err(Error::InvalidFormat(format!(
                "duplicate ODF attribute '{name}'"
            )));
        }
        element.try_set_attribute(&name, &value, "ODT ordered-element attribute")?;
    }
    Ok(())
}

fn append_text_control(
    reader: &NsReader<&[u8]>,
    tag_name: &str,
    source: &BytesStart<'_>,
    element: &mut super::element::Element,
) -> Result<()> {
    let value = match tag_name {
        "text:s" => {
            let mut count = 1usize;
            let mut count_seen = false;
            for attribute in source.attributes() {
                let attribute = attribute.map_err(|error| {
                    Error::InvalidFormat(format!("invalid text:s attribute: {error}"))
                })?;
                let (namespace, local_name) = reader.resolver().resolve_attribute(attribute.key);
                if matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == TEXT_NAMESPACE)
                    && local_name.as_ref() == b"c"
                {
                    if count_seen {
                        return Err(Error::InvalidFormat(
                            "duplicate expanded text:c attribute".to_string(),
                        ));
                    }
                    let decoded = attribute
                        .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                        .map_err(|error| {
                            Error::InvalidFormat(format!("invalid text:c value: {error}"))
                        })?;
                    count = decoded.parse().map_err(|_error| {
                        Error::InvalidFormat("text:c must be a non-negative integer".to_string())
                    })?;
                    count_seen = true;
                }
            }
            if count > 1_000_000 {
                return Err(Error::InvalidFormat(
                    "text:s count exceeds 1000000".to_string(),
                ));
            }
            element.try_append_spaces(count, "ODT ordered-element text")?;
            return Ok(());
        },
        "text:tab" => "\t",
        "text:line-break" => "\n",
        _ => return Ok(()),
    };
    element.try_append_text(value, "ODT ordered-element text")
}

pub(super) fn decode_reference(reference: &BytesRef<'_>) -> Result<String> {
    let character = litchi_odf_common::core::xml::decode_reference(reference)?;
    let mut encoded = [0_u8; 4];
    try_owned_string(
        character.encode_utf8(&mut encoded),
        "ODT character reference",
    )
}

#[cfg(test)]
mod display_tests {
    use super::*;
    use std::borrow::Cow;

    #[test]
    fn display_rows_borrow_flattened_cells_and_include_covered_positions() {
        let xml = r#"<table:table xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
            <table:table-rows><table:table-row><table:table-cell table:number-columns-spanned="2">
            <text:p><text:span>New</text:span> <text:span>York</text:span></text:p><text:p>Next</text:p>
            </table:table-cell><table:covered-table-cell/></table:table-row></table:table-rows>
            </table:table>"#;
        let blocks = Parser::ordered(xml, None, true, None).unwrap();
        let Some(OrderElement::Table(table)) = &blocks[0] else {
            panic!("expected a table")
        };
        let mut cells = table.display_rows().next().unwrap().cells();
        let first = cells.next().unwrap();
        assert_eq!(first.colspan(), 2);
        assert!(matches!(
            first.text().unwrap(),
            Cow::Borrowed("New York\nNext")
        ));
        assert!(cells.next().unwrap().is_covered());
        assert!(cells.next().is_none());
    }
}

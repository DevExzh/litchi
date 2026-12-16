//! Semantic footnote and endnote parsing plus inert authoring.

mod writing;

pub(crate) use writing::{
    insert_note_fragment_xml, replace_note_fragment_xml, validate_note_fragment,
};
pub use writing::{insert_note_xml, remove_note_xml, replace_note_xml};

use crate::elements::field::NoteBodyContent;
use crate::elements::xml::{
    TEXT_NAMESPACE, append_checked, append_text_control, decode_reference, is_bound,
    namespaced_attribute,
};
use litchi_core::{Error, Result};
use quick_xml::XmlVersion;
use quick_xml::events::Event;
use quick_xml::reader::NsReader;

const MAX_DEPTH: usize = 4_096;
const MAX_NOTES: usize = 1_000_000;
const MAX_NOTE_TEXT_BYTES: usize = 1_048_576;

fn try_push<T>(items: &mut Vec<T>, value: T, resource: &'static str) -> Result<()> {
    items
        .try_reserve(1)
        .map_err(|source| Error::Allocation { resource, source })?;
    items.push(value);
    Ok(())
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum NoteClass {
    Footnote,
    Endnote,
}

impl NoteClass {
    /// The ODF lexical value used by `text:note-class`.
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
        }
    }
}

/// A semantic ODF footnote or endnote.
///
/// Equality compares note metadata and the visible body text. Structured body
/// markup is available separately through [`Self::rich_body`] so existing
/// semantic equality remains stable across canonical XML serialization.
#[derive(Debug, Clone)]
pub struct Note {
    class: NoteClass,
    id: Option<String>,
    citation: String,
    label: Option<String>,
    body: String,
    rich_body: Option<NoteBodyContent>,
}

impl PartialEq for Note {
    fn eq(&self, other: &Self) -> bool {
        self.class == other.class
            && self.id == other.id
            && self.citation == other.citation
            && self.label == other.label
            && self.body == other.body
    }
}

impl Eq for Note {}

impl Note {
    /// Construct a plain-text footnote or endnote.
    ///
    /// Newlines in `body` are serialized as separate `text:p` elements. Use
    /// [`Self::with_rich_body`] when the note body needs structured ODF
    /// content.
    pub fn new(
        class: NoteClass,
        citation: impl Into<String>,
        body: impl Into<String>,
    ) -> Result<Self> {
        let value = Self {
            class,
            id: None,
            citation: citation.into(),
            label: None,
            body: body.into(),
            rich_body: None,
        };
        value.validate()?;
        Ok(value)
    }

    /// Construct a footnote or endnote with validated structured ODF content.
    ///
    /// The rich body is serialized structurally and remains inert: this API
    /// does not follow links, evaluate fields, or execute macros, scripts, or
    /// event listeners represented in the content.
    pub fn with_rich_body(
        class: NoteClass,
        citation: impl Into<String>,
        rich_body: NoteBodyContent,
    ) -> Result<Self> {
        let value = Self {
            class,
            id: None,
            citation: citation.into(),
            label: None,
            body: rich_body.display_text().to_string(),
            rich_body: Some(rich_body),
        };
        value.validate()?;
        Ok(value)
    }

    pub fn class(&self) -> NoteClass {
        self.class
    }
    pub fn id(&self) -> Option<&str> {
        self.id.as_deref()
    }
    pub fn citation(&self) -> &str {
        &self.citation
    }
    pub fn label(&self) -> Option<&str> {
        self.label.as_deref()
    }
    pub fn body(&self) -> &str {
        &self.body
    }

    /// Return the validated structured body supplied by authoring or parsed
    /// from an existing ODF note.
    ///
    /// All dynamic descendants remain inert. The parallel [`Self::body`]
    /// accessor provides the bounded visible-text projection.
    pub fn rich_body(&self) -> Option<&NoteBodyContent> {
        self.rich_body.as_ref()
    }

    /// Set the optional `text:id` metadata.
    pub fn set_id(&mut self, id: Option<String>) -> Result<()> {
        if let Some(value) = id.as_deref() {
            validate_note_text(value, "note ID")?;
        }
        self.id = id;
        Ok(())
    }

    /// Set the citation text emitted in `text:note-citation`.
    pub fn set_citation(&mut self, citation: impl Into<String>) -> Result<()> {
        let citation = citation.into();
        validate_note_text(&citation, "note citation")?;
        self.citation = citation;
        Ok(())
    }

    /// Set optional `text:label` metadata for the citation.
    pub fn set_label(&mut self, label: Option<String>) -> Result<()> {
        if let Some(value) = label.as_deref() {
            validate_note_text(value, "note citation label")?;
        }
        self.label = label;
        Ok(())
    }

    /// Set the plain-text note body.
    ///
    /// Newlines become separate `text:p` elements when the note is serialized.
    /// This clears any previously configured structured body.
    pub fn set_body(&mut self, body: impl Into<String>) -> Result<()> {
        let body = body.into();
        validate_note_text(&body, "note body")?;
        self.body = body;
        self.rich_body = None;
        Ok(())
    }

    /// Set validated structured ODF note-body content.
    ///
    /// Its visible-text projection becomes [`Self::body`]. The content remains
    /// inert: serializing a note never evaluates fields, follows links, or
    /// executes scripts, macros, or event listeners.
    pub fn set_rich_body(&mut self, rich_body: NoteBodyContent) -> Result<()> {
        rich_body.validate()?;
        let body = rich_body.display_text().to_string();
        validate_note_text(&body, "note body")?;
        self.body = body;
        self.rich_body = Some(rich_body);
        Ok(())
    }

    /// Validate this value for ODF note serialization.
    pub fn validate(&self) -> Result<()> {
        validate_note_text(&self.citation, "note citation")?;
        validate_note_text(&self.body, "note body")?;
        if let Some(value) = self.id.as_deref() {
            validate_note_text(value, "note ID")?;
        }
        if let Some(value) = self.label.as_deref() {
            validate_note_text(value, "note citation label")?;
        }
        if let Some(rich_body) = &self.rich_body {
            rich_body.validate()?;
            if self.body != rich_body.display_text() {
                return Err(Error::InvalidFormat(
                    "note body does not match structured note-body content".to_string(),
                ));
            }
        }
        Ok(())
    }
}

// Text chunks are validated on append. A text control can add only
// spaces, a tab or a line break, so the old prefix needs no new scan.
fn check_control_length(body: &str) -> Result<()> {
    if body.len() > MAX_NOTE_TEXT_BYTES {
        return Err(Error::InvalidFormat("invalid note body".into()));
    }
    Ok(())
}

fn validate_note_text(value: &str, context: &str) -> Result<()> {
    if value.len() > MAX_NOTE_TEXT_BYTES
        || value.chars().any(|character| {
            matches!(
                character,
                '\0'..='\u{8}' | '\u{b}' | '\u{c}' | '\u{e}'..='\u{1f}' | '\u{fffe}' | '\u{ffff}'
            )
        })
    {
        return Err(Error::InvalidFormat(format!("invalid {context}")));
    }
    Ok(())
}

struct ActiveNote {
    note: Note,
    depth: usize,
    citation_depth: Option<usize>,
    citation_seen: bool,
    body_depth: Option<usize>,
    body_seen: bool,
    paragraph_depth: Option<usize>,
    seen_paragraph: bool,
    skip_body_depth: Option<usize>,
    order: usize,
}

pub(crate) fn parse_notes(xml: &str) -> Result<Vec<Note>> {
    let mut reader = NsReader::from_str(xml);
    let mut scan = Notes::default();
    loop {
        let event = reader
            .read_event()
            .map_err(|e| Error::InvalidFormat(format!("invalid note XML: {e}")))?;
        let (namespace, event) = reader.resolver().resolve_event(event);
        let text_element = is_bound(&namespace, TEXT_NAMESPACE);
        if matches!(event, Event::Eof) {
            break;
        }
        scan.event(&reader, text_element, &event)?;
    }
    scan.finish(|| crate::elements::field::parse_note_body_contents(xml))
}

#[derive(Default)]
pub(crate) struct Notes {
    document_depth: usize,
    active: Vec<ActiveNote>,
    notes: Vec<(usize, Note)>,
    next_order: usize,
}

impl Notes {
    pub(crate) fn event(
        &mut self,
        reader: &NsReader<&[u8]>,
        text_element: bool,
        event: &Event<'_>,
    ) -> Result<()> {
        match event {
            Event::Start(element) => {
                self.document_depth = checked_depth(self.document_depth)?;
                for note in &mut self.active {
                    note.depth = checked_depth(note.depth)?;
                }
                if self
                    .active
                    .last()
                    .is_some_and(|note| note.citation_depth.is_some())
                {
                    return Err(Error::InvalidFormat(
                        "text:note-citation may contain only text".to_string(),
                    ));
                }
                if text_element && element.local_name().as_ref() == b"note" {
                    if self.next_order >= MAX_NOTES {
                        return Err(Error::InvalidFormat(format!(
                            "document exceeds {MAX_NOTES} notes"
                        )));
                    }
                    let class = match namespaced_attribute(
                        reader,
                        element,
                        TEXT_NAMESPACE,
                        b"note-class",
                        "note",
                    )?
                    .as_deref()
                    {
                        Some("footnote") => NoteClass::Footnote,
                        Some("endnote") => NoteClass::Endnote,
                        Some(value) => {
                            return Err(Error::InvalidFormat(format!(
                                "unsupported text:note-class '{value}'"
                            )));
                        },
                        None => {
                            return Err(Error::InvalidFormat(
                                "text:note requires text:note-class".to_string(),
                            ));
                        },
                    };
                    let id = namespaced_attribute(reader, element, TEXT_NAMESPACE, b"id", "note")?;
                    if let Some(id) = id.as_deref() {
                        validate_note_text(id, "note ID")?;
                    }
                    try_push(
                        &mut self.active,
                        ActiveNote {
                            note: Note {
                                class,
                                id,
                                citation: String::new(),
                                label: None,
                                body: String::new(),
                                rich_body: None,
                            },
                            depth: 1,
                            citation_depth: None,
                            citation_seen: false,
                            body_depth: None,
                            body_seen: false,
                            paragraph_depth: None,
                            seen_paragraph: false,
                            skip_body_depth: None,
                            order: self.next_order,
                        },
                        "ODT active-note parser stack",
                    )?;
                    self.next_order += 1;
                } else if !self.active.is_empty() {
                    let last = self.active.len() - 1;
                    if text_element && element.local_name().as_ref() == b"note-citation" {
                        if self.active[last].depth != 2
                            || self.active[last].citation_seen
                            || self.active[last].body_seen
                        {
                            return Err(Error::InvalidFormat(
                                "invalid text:note-citation placement".to_string(),
                            ));
                        }
                        self.active[last].citation_seen = true;
                        self.active[last].citation_depth = Some(self.active[last].depth);
                        self.active[last].note.label = namespaced_attribute(
                            reader,
                            element,
                            TEXT_NAMESPACE,
                            b"label",
                            "note citation",
                        )?;
                        if let Some(label) = self.active[last].note.label.as_deref() {
                            validate_note_text(label, "note citation label")?;
                        }
                    } else if text_element && element.local_name().as_ref() == b"note-body" {
                        if self.active[last].depth != 2
                            || !self.active[last].citation_seen
                            || self.active[last].body_seen
                        {
                            return Err(Error::InvalidFormat(
                                "invalid text:note-body placement".to_string(),
                            ));
                        }
                        for note in &mut self.active[..last] {
                            if note.body_depth.is_some() {
                                note.skip_body_depth = Some(note.depth);
                            }
                        }
                        self.active[last].body_seen = true;
                        self.active[last].body_depth = Some(self.active[last].depth);
                    } else {
                        for note in &mut self.active {
                            if note.body_depth.is_some()
                                && note.skip_body_depth.is_none()
                                && note.paragraph_depth.is_none()
                                && text_element
                                && matches!(element.local_name().as_ref(), b"p" | b"h")
                            {
                                if note.seen_paragraph {
                                    append_bounded_note_text(
                                        &mut note.note.body,
                                        "\n",
                                        "note body",
                                    )?;
                                }
                                note.seen_paragraph = true;
                                note.paragraph_depth = Some(note.depth);
                            }
                            if text_element
                                && note.paragraph_depth.is_some()
                                && note.skip_body_depth.is_none()
                            {
                                append_text_control(reader, element, &mut note.note.body)?;
                                check_control_length(&note.note.body)?;
                            }
                        }
                    }
                }
            },
            Event::Empty(element) if !self.active.is_empty() => {
                let last = self.active.len() - 1;
                if text_element && element.local_name().as_ref() == b"note" {
                    return Err(Error::InvalidFormat(
                        "text:note requires citation and body".to_string(),
                    ));
                } else if text_element && element.local_name().as_ref() == b"note-citation" {
                    if self.active[last].depth != 1
                        || self.active[last].citation_seen
                        || self.active[last].body_seen
                    {
                        return Err(Error::InvalidFormat(
                            "invalid text:note-citation placement".to_string(),
                        ));
                    }
                    self.active[last].citation_seen = true;
                    self.active[last].note.label = namespaced_attribute(
                        reader,
                        element,
                        TEXT_NAMESPACE,
                        b"label",
                        "note citation",
                    )?;
                    if let Some(label) = self.active[last].note.label.as_deref() {
                        validate_note_text(label, "note citation label")?;
                    }
                } else if text_element && element.local_name().as_ref() == b"note-body" {
                    if self.active[last].depth != 1
                        || !self.active[last].citation_seen
                        || self.active[last].body_seen
                    {
                        return Err(Error::InvalidFormat(
                            "invalid text:note-body placement".to_string(),
                        ));
                    }
                    self.active[last].body_seen = true;
                } else {
                    for note in &mut self.active {
                        if note.body_depth.is_some()
                            && note.skip_body_depth.is_none()
                            && text_element
                            && matches!(element.local_name().as_ref(), b"p" | b"h")
                        {
                            if note.seen_paragraph {
                                append_bounded_note_text(&mut note.note.body, "\n", "note body")?;
                            }
                            note.seen_paragraph = true;
                        } else if text_element
                            && note.paragraph_depth.is_some()
                            && note.skip_body_depth.is_none()
                        {
                            append_text_control(reader, element, &mut note.note.body)?;
                            check_control_length(&note.note.body)?;
                        }
                    }
                }
            },
            Event::Empty(element) if text_element && element.local_name().as_ref() == b"note" => {
                return Err(Error::InvalidFormat(
                    "text:note requires citation and body".to_string(),
                ));
            },
            Event::Text(value) if !self.active.is_empty() => {
                let value = value
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|e| Error::InvalidFormat(format!("invalid note text: {e}")))?;
                append_note_text(&mut self.active, &value)?;
            },
            Event::CData(value) if !self.active.is_empty() => {
                let value = value
                    .xml_content(XmlVersion::Explicit1_0)
                    .map_err(|e| Error::InvalidFormat(format!("invalid note CDATA: {e}")))?;
                append_note_text(&mut self.active, &value)?;
            },
            Event::GeneralRef(reference) if !self.active.is_empty() => {
                append_note_text(&mut self.active, &decode_reference(reference, "note")?)?;
            },
            Event::End(_) => {
                self.document_depth = self
                    .document_depth
                    .checked_sub(1)
                    .ok_or_else(|| Error::InvalidFormat("note XML stack underflow".to_string()))?;
                for note in &mut self.active {
                    if note.citation_depth == Some(note.depth) {
                        note.citation_depth = None;
                    }
                    if note.paragraph_depth == Some(note.depth) {
                        note.paragraph_depth = None;
                    }
                    if note.body_depth == Some(note.depth) {
                        note.body_depth = None;
                    }
                    if note.skip_body_depth == Some(note.depth) {
                        note.skip_body_depth = None;
                    }
                    note.depth = note
                        .depth
                        .checked_sub(1)
                        .ok_or_else(|| Error::InvalidFormat("note stack underflow".to_string()))?;
                }
                if let Some(finished) = self.active.pop_if(|note| note.depth == 0) {
                    if !finished.citation_seen || !finished.body_seen {
                        return Err(Error::InvalidFormat(
                            "text:note requires citation and body".to_string(),
                        ));
                    }
                    finished.note.validate()?;
                    try_push(
                        &mut self.notes,
                        (finished.order, finished.note),
                        "ODT note projection",
                    )?;
                }
            },
            _ => {},
        }
        Ok(())
    }
    pub(crate) fn finish(
        mut self,
        rich: impl FnOnce() -> Result<Vec<NoteBodyContent>>,
    ) -> Result<Vec<Note>> {
        if self.document_depth != 0 || !self.active.is_empty() {
            return Err(Error::InvalidFormat(
                "incomplete note XML structure".to_string(),
            ));
        }
        self.notes.sort_by_key(|(order, _)| *order);
        let mut projected = Vec::new();
        projected
            .try_reserve_exact(self.notes.len())
            .map_err(|source| Error::Allocation {
                resource: "ODT sorted note projection",
                source,
            })?;
        for (_, note) in self.notes {
            projected.push(note);
        }
        let mut notes = projected;
        if notes.is_empty() {
            return Ok(notes);
        }
        let rich_bodies = rich()?;
        if notes.len() != rich_bodies.len() {
            return Err(Error::InvalidFormat(
                "semantic note and structured note-body scans disagree".to_string(),
            ));
        }
        // Each note was validated at its closing tag and NoteBodyContent::new
        // checked its nodes and computed the display text. Only the agreement
        // between those two independent projections remains to be checked.
        for (note, rich_body) in notes.iter_mut().zip(rich_bodies) {
            if note.body != rich_body.display_text() {
                return Err(Error::InvalidFormat(
                    "semantic note text disagrees with structured note-body content".to_string(),
                ));
            }
            note.rich_body = Some(rich_body);
        }
        Ok(notes)
    }
}

fn append_note_text(active: &mut [ActiveNote], value: &str) -> Result<()> {
    for note in active {
        if note.citation_depth.is_some() {
            append_bounded_note_text(&mut note.note.citation, value, "note citation")?;
        } else if note.paragraph_depth.is_some() && note.skip_body_depth.is_none() {
            append_bounded_note_text(&mut note.note.body, value, "note body")?;
        }
    }
    Ok(())
}

fn append_bounded_note_text(target: &mut String, value: &str, context: &str) -> Result<()> {
    let new_len = target
        .len()
        .checked_add(value.len())
        .ok_or_else(|| Error::InvalidFormat(format!("invalid {context}")))?;
    if new_len > MAX_NOTE_TEXT_BYTES {
        return Err(Error::InvalidFormat(format!("invalid {context}")));
    }
    validate_note_text(value, context)?;
    append_checked(target, value)
}

fn checked_depth(depth: usize) -> Result<usize> {
    let depth = depth
        .checked_add(1)
        .ok_or_else(|| Error::InvalidFormat("note depth overflow".to_string()))?;
    if depth > MAX_DEPTH {
        return Err(Error::InvalidFormat(format!(
            "note nesting exceeds {MAX_DEPTH} levels"
        )));
    }
    Ok(depth)
}

#[cfg(test)]
mod tests {
    use super::*;

    const TEXT: &str = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";

    #[test]
    fn parses_nested_footnotes_and_endnotes_with_exact_content() {
        let xml = format!(
            r#"<x:text xmlns:x="{TEXT}"><x:p>Visible<x:note x:note-class="footnote" x:id="n&amp;1"><x:note-citation x:label="*">1&amp;</x:note-citation><x:note-body><x:p>First<x:s x:c="2"/>X</x:p><x:list><x:list-item><x:p>Outer <x:note x:note-class="endnote" x:id="inner"><x:note-citation>i</x:note-citation><x:note-body><x:p>Inner &amp; <![CDATA[body]]></x:p></x:note-body></x:note> after</x:p></x:list-item></x:list><x:p>Last</x:p></x:note-body></x:note></x:p></x:text>"#
        );
        let notes = parse_notes(&xml).unwrap();
        assert_eq!(notes.len(), 2);
        for note in &notes {
            note.validate().unwrap();
        }
        assert_eq!(notes[0].class(), NoteClass::Footnote);
        assert_eq!(notes[0].id(), Some("n&1"));
        assert_eq!(notes[0].citation(), "1&");
        assert_eq!(notes[0].label(), Some("*"));
        assert_eq!(notes[0].body(), "First  X\nOuter i after\nLast");
        assert_eq!(notes[1].class(), NoteClass::Endnote);
        assert_eq!(notes[1].id(), Some("inner"));
        assert_eq!(notes[1].citation(), "i");
        assert_eq!(notes[1].label(), None);
        assert_eq!(notes[1].body(), "Inner & body");
    }

    #[test]
    fn parses_libreoffice_structured_note_body_and_preserves_it_on_replacement() {
        let fixture = include_str!("../../../test-data/odf/odt/note-ordinary-numbering.fodt");
        let notes = parse_notes(fixture).unwrap();
        assert_eq!(notes.len(), 1);
        assert_eq!(notes[0].class(), NoteClass::Endnote);
        assert_eq!(notes[0].citation(), "i");
        assert_eq!(notes[0].body(), "xyz");
        let rich_body = notes[0].rich_body().unwrap();
        assert_eq!(rich_body.display_text(), "xyz");
        let crate::MetaFieldNode::Element(list) = &rich_body.nodes()[0] else {
            panic!("expected LibreOffice note body list");
        };
        assert_eq!(list.namespace_uri, TEXT);
        assert_eq!(list.local_name, "list");
        assert!(list.attributes.iter().any(|attribute| {
            attribute.namespace_uri == TEXT
                && attribute.local_name == "style-name"
                && attribute.value == "L2"
        }));

        let replaced = replace_note_xml(fixture, 0, &notes[0]).unwrap();
        let reparsed = parse_notes(&replaced).unwrap();
        assert_eq!(reparsed, notes);
        assert_eq!(reparsed[0].rich_body(), notes[0].rich_body());
    }

    #[test]
    fn parses_libreoffice_note_body_fixture_variants() {
        let fixtures = [
            (
                "nested note",
                include_str!("../../../test-data/odf/odt/note-nested.fodt"),
            ),
            (
                "drawing anchored in note",
                include_str!("../../../test-data/odf/odt/note-drawing.fodt"),
            ),
            (
                "hyperlink host",
                include_str!("../../../test-data/odf/odt/note-hyperlink-host.fodt"),
            ),
            (
                "tracked changes",
                include_str!("../../../test-data/odf/odt/note-tracked-changes.fodt"),
            ),
        ];
        for (name, fixture) in fixtures {
            assert!(parse_notes(fixture).is_ok(), "failed to parse {name}");
        }
    }

    #[test]
    fn notes_reject_invalid_structure_and_ambiguous_metadata() {
        let missing_class = format!(
            r#"<x:note xmlns:x="{TEXT}"><x:note-citation>1</x:note-citation><x:note-body/></x:note>"#
        );
        assert!(parse_notes(&missing_class).is_err());
        let invalid_class = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="side"><x:note-citation>1</x:note-citation><x:note-body/></x:note>"#
        );
        assert!(parse_notes(&invalid_class).is_err());
        let missing_body = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-citation>1</x:note-citation></x:note>"#
        );
        assert!(parse_notes(&missing_body).is_err());
        let wrong_order = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-body/><x:note-citation>1</x:note-citation></x:note>"#
        );
        assert!(parse_notes(&wrong_order).is_err());
        let duplicate = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-citation>1</x:note-citation><x:note-citation>2</x:note-citation><x:note-body/></x:note>"#
        );
        assert!(parse_notes(&duplicate).is_err());
        let citation_child = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-citation><x:span>1</x:span></x:note-citation><x:note-body/></x:note>"#
        );
        assert!(parse_notes(&citation_child).is_err());
        let aliases = format!(
            r#"<x:note xmlns:x="{TEXT}" xmlns:y="{TEXT}" x:note-class="footnote" y:note-class="endnote"><x:note-citation>1</x:note-citation><x:note-body/></x:note>"#
        );
        assert!(parse_notes(&aliases).is_err());
        let empty = format!(r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"/>"#);
        assert!(parse_notes(&empty).is_err());
        let non_block_body = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-citation>1</x:note-citation><x:note-body>not a block</x:note-body></x:note>"#
        );
        assert!(parse_notes(&non_block_body).is_err());
        let invalid_body_child = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-citation>1</x:note-citation><x:note-body><x:span>not a block</x:span></x:note-body></x:note>"#
        );
        assert!(parse_notes(&invalid_body_child).is_err());
        let attributed_body = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-citation>1</x:note-citation><x:note-body x:style-name="not-permitted"/></x:note>"#
        );
        assert!(parse_notes(&attributed_body).is_err());
        let active_body = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-citation>1</x:note-citation><x:note-body><x:p>body<?unsafe data?></x:p></x:note-body></x:note>"#
        );
        assert!(parse_notes(&active_body).is_err());
        assert!(parse_notes("<x:note>").is_err());
    }

    #[test]
    fn notes_enforce_nesting_bound() {
        let mut xml = format!(
            r#"<x:note xmlns:x="{TEXT}" x:note-class="footnote"><x:note-citation>1</x:note-citation><x:note-body><x:p>"#
        );
        for _ in 0..MAX_DEPTH {
            xml.push_str("<x:span>");
        }
        for _ in 0..MAX_DEPTH {
            xml.push_str("</x:span>");
        }
        xml.push_str("</x:p></x:note-body></x:note>");
        assert!(parse_notes(&xml).is_err());
    }
}

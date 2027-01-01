//! Footnote and endnote elements with their identities.
use super::super::{Body, Kind, Node, NodeId, ParagraphPropertyUpdate, TextPropertyUpdate};
use super::{
    BodyEdits, MAX_GENERATED_CELLS, Ns, Result, StyleFamily, invalid, push_attribute,
    render_paragraph, xml,
};
use std::collections::HashSet;

impl<'a> Node<'a> {
    /// Whether this is a footnote or an endnote.
    pub(super) fn is_note(self) -> bool {
        matches!(self.kind(), Kind::Footnote | Kind::Endnote)
    }

    /// Whether a child of kind `child` may be inserted into this node. A note
    /// cannot lie inside a note or a comment, nor a comment inside a comment.
    #[must_use]
    pub fn admits(self, child: Kind) -> bool {
        super::admits(self.kind(), child) && !self.nests(child)
    }

    fn nests(self, child: Kind) -> bool {
        let inside = |outer: fn(Kind) -> bool| {
            std::iter::successors(Some(self), |node| node.parent()).any(|node| outer(node.kind()))
        };
        match child {
            Kind::Footnote | Kind::Endnote => {
                inside(|kind| matches!(kind, Kind::Footnote | Kind::Endnote | Kind::Annotation))
            },
            Kind::Annotation => inside(|kind| kind == Kind::Annotation),
            _ => false,
        }
    }

    /// Whether `moved`, or a note or comment it contains, may lie inside
    /// this node.
    pub(super) fn admits_content(self, moved: Self) -> bool {
        let end = moved.range().end;
        !self.nests(moved.kind())
            && (moved.id().0 + 1..)
                .map_while(|id| self.body().node(NodeId(id)))
                .take_while(|node| node.range().start < end)
                .all(|node| !self.nests(node.kind()))
    }

    /// Whether a bookmark covers text up to an end mark of its own.
    #[must_use]
    pub fn covers_range(self) -> bool {
        self.kind() == Kind::Bookmark
            && xml::tag_name(self.start_tag()).ends_with(":bookmark-start")
    }

    /// The paragraphs, headings and spans that format the text of a note
    /// or hyperlink. The citation, frames and nested tables are left out.
    pub fn text_nodes(self) -> impl Iterator<Item = Self> {
        self.cell_nodes()
            .filter(|node| matches!(node.kind(), Kind::Paragraph | Kind::Heading | Kind::Span))
    }
}

impl BodyEdits {
    /// Format each paragraph of a note. A span overrides its paragraph, so it
    /// takes the character properties as well.
    pub(super) fn expand_note(
        &mut self,
        body: Body<'_>,
        note: Node<'_>,
        text: &TextPropertyUpdate,
        paragraph: &ParagraphPropertyUpdate,
    ) -> Result<()> {
        for (index, node) in note.text_nodes().enumerate() {
            if index >= MAX_GENERATED_CELLS {
                return Err(invalid("too many formatted nodes in an ODT note"));
            }
            if node.kind() != Kind::Span && !paragraph.is_empty() {
                self.set_paragraph_properties(body, node.id(), paragraph)?;
            }
            if !text.is_empty() {
                self.set_text_properties(body, node.id(), text)?;
            }
        }
        Ok(())
    }

    pub(super) fn render_note(
        &mut self,
        out: &mut String,
        body: Body<'_>,
        endnote: bool,
        text: &str,
        properties: Option<&(TextPropertyUpdate, ParagraphPropertyUpdate)>,
    ) -> Result<()> {
        let prefixes = body.prefixes();
        xml::check_text(text, "note text")?;
        let (class, prefix) = if endnote {
            ("endnote", "edn")
        } else {
            ("footnote", "ftn")
        };
        let style = properties
            .filter(|(character, paragraph)| !(character.is_empty() && paragraph.is_empty()))
            .map(|(character, paragraph)| {
                character.validate()?;
                paragraph.validate()?;
                self.styles.derive(
                    body,
                    StyleFamily::Paragraph,
                    None,
                    Some(character),
                    Some(paragraph),
                )
            })
            .transpose()?;
        let citation = self.note_citation(body, endnote);
        let id = self.note_id(body, prefix);
        prefixes.tag(out, "<", Ns::Text, "note", "");
        push_attribute(out, prefixes, Ns::Text, "id", &id);
        push_attribute(out, prefixes, Ns::Text, "note-class", class);
        prefixes.tag(out, "><", Ns::Text, "note-citation", ">");
        out.push_str(&citation.to_string());
        prefixes.tag(out, "</", Ns::Text, "note-citation", ">");
        prefixes.tag(out, "<", Ns::Text, "note-body", ">");
        render_paragraph(out, prefixes, style.as_deref(), text);
        prefixes.tag(out, "</", Ns::Text, "note-body", ">");
        prefixes.tag(out, "</", Ns::Text, "note", ">");
        Ok(())
    }

    fn note_citation(&mut self, body: Body<'_>, endnote: bool) -> usize {
        let counts = self.generated.notes(body);
        let count = if endnote {
            &mut counts.endnotes
        } else {
            &mut counts.footnotes
        };
        *count += 1;
        *count
    }

    /// Writer may reuse an ID across notes hidden in different deletions.
    pub(super) fn restore_note_id(&mut self, body: Body<'_>, tag: &mut String) {
        let p = body.prefixes();
        if let Some(id) = xml::attribute(tag, p, Ns::Text, "id")
            && !self.generated.notes(body).ids.insert(id.into_owned())
        {
            let prefix =
                if xml::attribute(tag, p, Ns::Text, "note-class").as_deref() == Some("endnote") {
                    "edn"
                } else {
                    "ftn"
                };
            let id = self.note_id(body, prefix);
            self.generated.notes(body).ids.insert(id.clone());
            super::apply_attribute(tag, p, Ns::Text, "id", Some(&id));
        }
    }

    fn note_id(&mut self, body: Body<'_>, prefix: &str) -> String {
        let notes = self.generated.notes(body);
        loop {
            notes.next += 1;
            let id = format!("{prefix}{}", notes.next);
            if !notes.ids.contains(&id) {
                return id;
            }
        }
    }
}

/// The notes of the source and those added since. The source is read once, so
/// that many notes added together cost one pass.
#[derive(Debug, Default)]
pub(super) struct Notes {
    footnotes: usize,
    endnotes: usize,
    next: usize,
    ids: HashSet<String>,
}

impl super::Generated {
    fn notes(&mut self, body: Body<'_>) -> &mut Notes {
        self.notes.get_or_insert_with(|| {
            let mut notes = Notes::default();
            for node in body.nodes().filter(|node| node.is_note()) {
                if node.kind() == Kind::Endnote {
                    notes.endnotes += 1;
                } else {
                    notes.footnotes += 1;
                }
                if let Some(id) = node.raw_attribute(Ns::Text, "id") {
                    notes.ids.insert(id.into_owned());
                }
            }
            notes.next = notes.ids.len();
            Box::new(notes)
        })
    }
}

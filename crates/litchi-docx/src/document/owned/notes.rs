//! Footnotes and endnotes staged with a main-document edit.
//!
//! A note lives in the footnotes or endnotes part and is referenced from the
//! main story by a reference run. Adding one stages the part's replacement
//! (or the new part and its relationship) as a graph change and the
//! reference run as an inline insertion, so one commit publishes both, as
//! comments do. Removal strips the note and every run holding its reference.

mod format;
mod guard;
pub use format::NoteFormat;

use litchi_core::Position;

use super::super::{ElementPath, Error, Refusal, Result};
use super::Edit;
use super::stories::text_run;
use crate::Package;
use crate::part_scan::{self, Tree, qualified};

const WORD_NAMESPACE: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STRICT_WORD_NAMESPACE: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

/// Which notes part a note belongs to.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum NoteKind {
    /// A footnote (`w:footnote` in the footnotes part).
    Footnote,
    /// An endnote (`w:endnote` in the endnotes part).
    Endnote,
}

impl NoteKind {
    /// The note element's local name.
    #[must_use]
    pub const fn local_name(self) -> &'static str {
        match self {
            Self::Footnote => "footnote",
            Self::Endnote => "endnote",
        }
    }

    const fn part_root(self) -> &'static str {
        match self {
            Self::Footnote => "footnotes",
            Self::Endnote => "endnotes",
        }
    }

    const fn reference(self) -> &'static str {
        match self {
            Self::Footnote => "footnoteReference",
            Self::Endnote => "endnoteReference",
        }
    }

    const fn mark(self) -> &'static str {
        match self {
            Self::Footnote => "footnoteRef",
            Self::Endnote => "endnoteRef",
        }
    }

    const fn text_style(self) -> &'static str {
        match self {
            Self::Footnote => "FootnoteText",
            Self::Endnote => "EndnoteText",
        }
    }

    const fn reference_style(self) -> &'static str {
        match self {
            Self::Footnote => "FootnoteReference",
            Self::Endnote => "EndnoteReference",
        }
    }

    pub(crate) fn relationship(self, strict: bool) -> &'static str {
        match (self, strict) {
            (Self::Footnote, false) => litchi_opc::constants::relationship_type::FOOTNOTES,
            (Self::Endnote, false) => litchi_opc::constants::relationship_type::ENDNOTES,
            (Self::Footnote, true) => {
                "http://purl.oclc.org/ooxml/officeDocument/relationships/footnotes"
            },
            (Self::Endnote, true) => {
                "http://purl.oclc.org/ooxml/officeDocument/relationships/endnotes"
            },
        }
    }

    pub(crate) fn matches_relationship(self, ty: &str) -> bool {
        ty == self.relationship(false) || ty == self.relationship(true)
    }

    const fn content_type(self) -> &'static str {
        match self {
            Self::Footnote => litchi_opc::constants::content_type::WML_FOOTNOTES,
            Self::Endnote => litchi_opc::constants::content_type::WML_ENDNOTES,
        }
    }
}

/// A note to add: one paragraph of text after the note's reference mark.
///
/// ```
/// use litchi_docx::document::NewNote;
///
/// assert_eq!(NewNote::new("See the appendix.").text(), "See the appendix.");
/// ```
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NewNote {
    text: String,
}

impl NewNote {
    /// A note holding `text`; a line feed becomes a break, a tab a tab.
    #[must_use]
    pub fn new(text: impl Into<String>) -> Self {
        Self { text: text.into() }
    }

    /// The text.
    #[must_use]
    pub fn text(&self) -> &str {
        &self.text
    }
}

impl Edit<Package> {
    /// Add `note` of `kind`, referenced from the paragraph at `paragraph`
    /// before its direct run `at` (after its last child for `None`), and
    /// return the note's identifier. The note and its reference are written
    /// as OfficeCLI writes them: a `FootnoteText` paragraph that starts with
    /// a superscript reference mark, and a `FootnoteReference` run.
    ///
    /// ```
    /// use litchi_core::Position;
    /// use litchi_docx::document::{ElementPath, ElementStep, NewNote, NoteKind};
    ///
    /// let mut builder = litchi_docx::Builder::new()?;
    /// builder.document()?.add_paragraph_with_text("Claim");
    /// let package = builder.build()?;
    /// let mut edit = package.edit()?;
    /// let id = edit.add_note_at(
    ///     NoteKind::Footnote,
    ///     &ElementPath::new([ElementStep::Paragraph(Position::new(0))]),
    ///     None,
    ///     &NewNote::new("Source."),
    /// )?;
    /// let next = edit.commit()?.into_package();
    /// let notes = next.document()?.footnotes()?;
    /// assert_eq!(notes[0].id(), id);
    /// assert_eq!(notes[0].text()?.trim(), "Source.");
    /// # Ok::<(), Box<dyn std::error::Error>>(())
    /// ```
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for a missing paragraph or run, an insertion
    /// point inside a field, text XML cannot carry, or a malformed part.
    pub fn add_note_at(
        &mut self,
        kind: NoteKind,
        paragraph: &ElementPath,
        at: Option<Position>,
        note: &NewNote,
    ) -> Result<u32> {
        let strict = self.is_strict()?;
        let part = self.related_part(kind.relationship(strict))?;
        let current = match &part {
            Some((name, _)) => self
                .part_payload(name)?
                .ok_or_else(|| crate::Error::PartNotFound(name.clone()))?
                .to_vec(),
            None => empty_part(kind, strict).into_bytes(),
        };
        let tree = part_scan::scan(&current, 1).map_err(Error::Document)?;
        let id = note_ids(&tree, kind)
            .into_iter()
            .max()
            .map_or(Ok(1), |maximum| {
                u32::try_from(maximum.max(0))
                    .ok()
                    .and_then(|maximum| maximum.checked_add(1))
                    .ok_or_else(invalid_value)
            })?;
        let root = tree.root().map_err(Error::Document)?;
        let prefix = root.prefix.to_vec();
        let markup = note_markup(&prefix, kind, id, &note.text)?;
        let updated = if root.empty {
            let mut replacement = current[root.start..root.tag_end - 2].to_vec();
            replacement.push(b'>');
            replacement.extend_from_slice(&markup);
            replacement.extend_from_slice(
                format!("</{}>", qualified(&prefix, kind.part_root())).as_bytes(),
            );
            part_scan::splice(&current, root.start, root.end, &replacement)
        } else {
            part_scan::splice(&current, root.close, root.close, &markup)
        };
        self.inner_mut()?.insert_run_markup_at(paragraph, at, |prefix| {
            let q = |local: &str| qualified(prefix, local);
            Ok(format!(
                r#"<{r}><{rpr}><{rstyle} {val}="{style}"/></{rpr}><{reference} {id_attribute}="{id}"/></{r}>"#,
                r = q("r"),
                rpr = q("rPr"),
                rstyle = q("rStyle"),
                val = q("val"),
                style = kind.reference_style(),
                reference = q(kind.reference()),
                id_attribute = q("id"),
            )
            .into_bytes())
        })?;
        match part {
            Some((name, _)) => {
                self.replace_part(&name, updated)?;
            },
            None => {
                self.stage_related_part(
                    kind.relationship(strict),
                    ("", kind.part_root(), ".xml"),
                    true,
                    kind.content_type(),
                    updated,
                )?;
            },
        }
        Ok(id)
    }

    /// Replace the text of a normal note, retaining the first visible
    /// content run's formatting and leaving reference and empty runs untouched.
    /// Line endings are normalized to line feeds and tabs remain tabs.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an ambiguous or shared target, content
    /// that cannot be replaced in full, or text XML cannot carry.
    pub fn set_note_text(&mut self, kind: NoteKind, id: u32, text: &str) -> Result<&mut Self> {
        let (name, xml) = self.note_target(kind)?;
        self.replace_note_in(kind, id, text, name, xml)
    }

    /// Replace text by zero-based position in the visible note catalog.
    /// The catalog and the physical guard use the same staged part payload.
    ///
    /// # Errors
    /// Returns a typed refusal for a missing or ambiguous target or text
    /// that cannot be written exactly, as [`Self::set_note_text`] does.
    pub fn set_note_text_at(
        &mut self,
        kind: NoteKind,
        position: Position,
        text: &str,
    ) -> Result<&mut Self> {
        use crate::footnote::Note;
        let (name, xml) = self.note_target(kind)?;
        let notes = match kind {
            NoteKind::Footnote => Note::footnotes_from_xml(xml.clone())?,
            NoteKind::Endnote => Note::endnotes_from_xml(xml.clone())?,
        };
        let id = notes.get(position.get()).ok_or_else(not_found)?.id();
        drop(notes);
        self.replace_note_in(kind, id, text, name, xml)
    }

    fn replace_note_in(
        &mut self,
        kind: NoteKind,
        id: u32,
        text: &str,
        name: String,
        xml: std::sync::Arc<Vec<u8>>,
    ) -> Result<&mut Self> {
        let target = guard::Target::resolve(&xml, kind, id, false)?;
        if text.contains(['\u{fffe}', '\u{ffff}']) {
            return Err(invalid_value());
        }
        let normalized;
        let text = if text.contains('\r') {
            normalized = text.replace("\r\n", "\n").replace('\r', "\n");
            &normalized
        } else {
            text
        };
        if target.rich {
            // An equal write on an otherwise non-replaceable note is safe
            // only after proving the physical note identity.
            if part_scan::note_matches(&xml[target.note], text)? {
                return Ok(self);
            }
            return Err(guard::complex());
        }
        let equal = target.text == text && !target.other_controls;
        let source = if text.is_empty() {
            0
        } else {
            self.replacement_source(&target, equal)?
        };
        if equal {
            return Ok(self);
        }
        let mut output = Vec::with_capacity(xml.len());
        let mut cursor = 0;
        if let Some(first) = target.runs.get(source) {
            let open = &xml[first.range.start..first.open_end];
            let properties = first.properties.clone().map(|range| &xml[range]);
            let mut replacement = text_run(tag_prefix(open), properties, text)?;
            // A run may bind its own prefix or the prefixes of its properties.
            if open.windows(5).any(|w| w == b"xmlns") {
                let end = replacement
                    .iter()
                    .position(|&b| b == b'>')
                    .ok_or_else(guard::complex)?;
                replacement.splice(..=end, open.iter().copied());
            }
            for (index, run) in target.runs.iter().enumerate() {
                output.extend_from_slice(&xml[cursor..run.range.start]);
                if index == source {
                    output.extend_from_slice(&replacement);
                }
                cursor = run.range.end;
            }
        } else {
            let p = target.paragraph.ok_or_else(not_found)?;
            let open = &xml[p.clone()];
            let prefix = tag_prefix(open);
            let markup = text_run(prefix, None, text)?;
            if open.ends_with(b"/>") {
                output.extend_from_slice(&xml[..p.end - 2]);
                output.push(b'>');
                output.extend_from_slice(&markup);
                output.extend_from_slice(format!("</{}>", qualified(prefix, "p")).as_bytes());
                cursor = p.end;
            } else {
                cursor = target.close.ok_or_else(guard::complex)?;
                output.extend_from_slice(&xml[..cursor]);
                output.extend_from_slice(&markup);
            }
        }
        output.extend_from_slice(&xml[cursor..]);
        let end = output.len() - (xml.len() - target.note.end);
        let updated = &output[target.note.start..end];
        if !part_scan::note_matches(updated, text)? {
            return Err(guard::complex());
        }
        self.replace_part(&name, output)
    }

    /// Remove note `id` of `kind` and every main-story run holding its
    /// reference.
    ///
    /// # Errors
    ///
    /// Returns [`Refusal::BlockNotFound`] for an unknown note.
    pub fn remove_note(&mut self, kind: NoteKind, id: u32) -> Result<&mut Self> {
        let (name, xml) = self.notes_part(kind)?;
        let tree = part_scan::scan(&xml, 1).map_err(Error::Document)?;
        let note = find_note(&tree, kind, id).ok_or_else(not_found)?;
        let element = &tree.elements[note];
        let updated = part_scan::splice(&xml, element.start, element.end, &[]);
        self.replace_part(&name, updated)?;
        self.inner_mut()?
            .strip_note_references(kind.reference().as_bytes(), i64::from(id))?;
        Ok(self)
    }

    pub(super) fn notes_part(&self, kind: NoteKind) -> Result<(String, Vec<u8>)> {
        let (name, _) = self
            .related_part(kind.relationship(self.is_strict()?))?
            .ok_or_else(not_found)?;
        let xml = self
            .part_payload(&name)?
            .ok_or_else(|| crate::Error::PartNotFound(name.clone()))?;
        Ok((name, xml.to_vec()))
    }
}

/// The identifiers of every note of `kind` in a notes part.
fn note_ids(tree: &Tree, kind: NoteKind) -> Vec<i64> {
    tree.children(0)
        .filter(|child| tree.elements[*child].is(kind.local_name().as_bytes()))
        .filter_map(|child| tree.elements[child].attribute(b"id")?.trim().parse().ok())
        .collect()
}

/// The element index of note `id` of `kind`; separators never match.
pub(super) fn find_note(tree: &Tree, kind: NoteKind, id: u32) -> Option<usize> {
    tree.children(0).find(|child| {
        let element = &tree.elements[*child];
        element.is(kind.local_name().as_bytes())
            && element
                .attribute(b"id")
                .and_then(|value| value.trim().parse::<i64>().ok())
                == Some(i64::from(id))
            && element
                .attribute(b"type")
                .is_none_or(|kind| kind == "normal")
    })
}

/// A notes part holding only Word's separator notes.
fn empty_part(kind: NoteKind, strict: bool) -> String {
    let namespace = if strict {
        STRICT_WORD_NAMESPACE
    } else {
        WORD_NAMESPACE
    };
    let root = kind.part_root();
    let note = kind.local_name();
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{root} xmlns:w="{namespace}"><w:{note} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{note}><w:{note} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{note}></w:{root}>"#
    )
}

/// The markup of note `id`.
fn note_markup(prefix: &[u8], kind: NoteKind, id: u32, text: &str) -> Result<Vec<u8>> {
    let q = |local: &str| qualified(prefix, local);
    let mut xml = format!(
        r#"<{note} {id_attribute}="{id}"><{p}><{ppr}><{pstyle} {val}="{style}"/></{ppr}><{r}><{rpr}><{valign} {val}="superscript"/></{rpr}><{mark}/></{r}>"#,
        note = q(kind.local_name()),
        id_attribute = q("id"),
        p = q("p"),
        ppr = q("pPr"),
        pstyle = q("pStyle"),
        val = q("val"),
        style = kind.text_style(),
        r = q("r"),
        rpr = q("rPr"),
        valign = q("vertAlign"),
        mark = q(kind.mark()),
    )
    .into_bytes();
    xml.extend_from_slice(&text_run(prefix, None, text)?);
    xml.extend_from_slice(format!("</{}></{}>", q("p"), q(kind.local_name())).as_bytes());
    Ok(xml)
}

const fn invalid_value() -> Error {
    Error::Refused {
        position: 0,
        reason: Refusal::InvalidPropertyValue,
    }
}

const fn not_found() -> Error {
    Error::Refused {
        position: 0,
        reason: Refusal::BlockNotFound,
    }
}

/// Prefix of a validated start tag, excluding the colon.
fn tag_prefix(tag: &[u8]) -> &[u8] {
    let name = tag[1..]
        .split(|b| b.is_ascii_whitespace() || matches!(b, b'>' | b'/'))
        .next()
        .unwrap_or_default();
    name.iter()
        .position(|&b| b == b':')
        .map_or(&[], |at| &name[..at])
}

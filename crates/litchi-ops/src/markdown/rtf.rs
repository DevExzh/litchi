//! RTF inline projection: hyperlinks and note references placed in the body
//! paragraphs by their offsets in the body text.
//!
//! An RTF field keeps its cached result apart from the body text and records
//! where it stands. A `HYPERLINK` field becomes a Markdown link around its
//! result at that place, and another field shows its result as plain text
//! there. A footnote or endnote reference becomes a note
//! reference, and the note's text its definition after the body.

use std::collections::HashMap;
use std::ops::Range;

use litchi_markdown::escape;

use super::inline::{NoteKey, Piece};
use super::unrepresentable;
use crate::Result;

/// The hyperlinks and notes of an RTF document, by body paragraph.
pub(super) struct RtfContext {
    /// What each body paragraph shows besides its runs, by its index in
    /// body order, each at a byte offset in the paragraph's text.
    inserts: HashMap<usize, Vec<(usize, Insert)>>,
    /// The note definitions, in source order: each note's key and its
    /// escaped Markdown text.
    notes: Vec<(NoteKey, String)>,
}

/// Something the projection places between the characters of a paragraph.
enum Insert {
    /// A hyperlink with its shown text.
    Link {
        text: String,
        destination: String,
        title: Option<String>,
    },
    /// A note reference.
    Note(NoteKey),
}

impl RtfContext {
    /// Read the hyperlinks and notes of `document`.
    ///
    /// # Errors
    ///
    /// Refuses a hyperlink or note reference the body paragraphs cannot
    /// hold: one in a table cell, a note or another field's result, one at a
    /// position outside every paragraph, and a hyperlink whose shown text
    /// spans lines.
    pub(super) fn new(document: &litchi_rtf::raw::Tree<'_>) -> Result<Self> {
        let ranges = document.paragraph_text_ranges();
        let mut inserts: HashMap<usize, Vec<(usize, Insert)>> = HashMap::new();
        let place = |inserts: &mut HashMap<usize, Vec<(usize, Insert)>>,
                     position: usize,
                     insert: Insert,
                     what: &str|
         -> Result<()> {
            let (index, offset) = locate(&ranges, position).ok_or_else(|| {
                unrepresentable(format!(
                    "Markdown export cannot place an RTF {what} outside the body paragraphs"
                ))
            })?;
            inserts.entry(index).or_default().push((offset, insert));
            Ok(())
        };

        for field in document.fields() {
            let Some(link) = field.hyperlink() else {
                // Another field, or a hyperlink whose instruction cannot be
                // read, shows its cached result as plain text where it
                // stands in a body paragraph, unless Word hides it. A
                // result that spans lines cannot stand inside one.
                let text = field.result.as_ref();
                if field.owner == litchi_rtf::FieldOwner::Body
                    && !text.is_empty()
                    && !hides_result(&field.instruction)
                    && !text.contains(['\n', '\r'])
                    && let Some((index, offset)) = locate(&ranges, field.position)
                {
                    inserts.entry(index).or_default().push((
                        offset,
                        Insert::Link {
                            text: text.to_owned(),
                            destination: String::new(),
                            title: None,
                        },
                    ));
                }
                continue;
            };
            match field.owner {
                litchi_rtf::FieldOwner::Body => {},
                // Header and footer stories are not part of the export.
                litchi_rtf::FieldOwner::Header | litchi_rtf::FieldOwner::Footer => continue,
                _ => {
                    return Err(unrepresentable(
                        "Markdown export cannot place an RTF hyperlink outside the body paragraphs",
                    ));
                },
            }
            let text = field.result.as_ref();
            if text.is_empty() {
                // A hyperlink with no cached result shows nothing.
                continue;
            }
            if text.contains(['\n', '\r']) {
                return Err(unrepresentable(
                    "Markdown export cannot keep an RTF hyperlink whose text spans lines",
                ));
            }
            let mut destination = String::new();
            if let Some(target) = link.external_target() {
                destination.push_str(target);
            }
            if let Some(bookmark) = link.bookmark() {
                destination.push('#');
                destination.push_str(bookmark);
            }
            let insert = if destination.is_empty() {
                // A field with no target shows its result as plain text.
                Insert::Link {
                    text: text.to_owned(),
                    destination: String::new(),
                    title: None,
                }
            } else {
                Insert::Link {
                    text: text.to_owned(),
                    destination: escape::link_destination(&destination).into_owned(),
                    title: link.screen_tip().map(str::to_owned),
                }
            };
            place(&mut inserts, field.position, insert, "hyperlink")?;
        }

        let mut notes = Vec::new();
        let (mut footnotes, mut endnotes) = (0u32, 0u32);
        for (note, in_body_text) in document.notes_with_placement() {
            let key = if note.is_footnote {
                footnotes = footnotes.saturating_add(1);
                NoteKey::Footnote(footnotes)
            } else {
                endnotes = endnotes.saturating_add(1);
                NoteKey::Endnote(endnotes)
            };
            if !in_body_text {
                return Err(unrepresentable(
                    "Markdown export cannot place an RTF note referenced from a table cell or field result",
                ));
            }
            place(
                &mut inserts,
                note.position,
                Insert::Note(key),
                "note reference",
            )?;
            let body = note
                .content
                .trim()
                .lines()
                .map(|line| escape::text(line.trim_end()).into_owned())
                .collect::<Vec<_>>()
                .join("\n");
            notes.push((key, body));
        }
        for paragraph in inserts.values_mut() {
            paragraph.sort_by_key(|(offset, _)| *offset);
        }
        Ok(Self { inserts, notes })
    }

    /// Whether the document has nothing to place.
    pub(super) fn is_empty(&self) -> bool {
        self.inserts.is_empty() && self.notes.is_empty()
    }

    /// The pieces of the body paragraph at `index` whose runs show `texts`,
    /// leaving out its first `skip` bytes (a list marker), or `None` when
    /// the paragraph shows only its runs.
    ///
    /// # Errors
    ///
    /// Refuses a list marker that holds a hyperlink or note reference.
    pub(super) fn project(
        &self,
        index: usize,
        texts: &[String],
        skip: usize,
    ) -> Result<Option<Vec<(usize, Piece)>>> {
        let Some(inserts) = self.inserts.get(&index) else {
            return Ok(None);
        };
        if inserts.iter().any(|(offset, _)| *offset < skip) {
            return Err(unrepresentable(
                "Markdown export cannot keep an RTF hyperlink or note reference inside a list marker",
            ));
        }
        let mut pieces = Vec::new();
        let mut inserts = inserts.iter().peekable();
        let mut start = 0usize;
        let last = texts.len().saturating_sub(1);
        for (run, text) in texts.iter().enumerate() {
            let end = start.saturating_add(text.len());
            let mut cursor = start;
            while let Some((offset, insert)) =
                inserts.next_if(|(offset, _)| *offset < end || run == last)
            {
                let offset = (*offset).min(end);
                push_text(&mut pieces, run, text, cursor.max(skip), offset, start);
                cursor = cursor.max(offset);
                push_insert(&mut pieces, run, insert);
            }
            push_text(&mut pieces, run, text, cursor.max(skip), end, start);
            start = end;
        }
        // A paragraph with no runs still shows what it holds.
        for (_, insert) in inserts {
            push_insert(&mut pieces, 0, insert);
        }
        Ok(Some(pieces))
    }

    /// The note definitions, in source order.
    pub(super) fn notes(&self) -> &[(NoteKey, String)] {
        &self.notes
    }
}

/// Whether Word hides the result of the field whose instruction is
/// `instruction`: a `SEQ` field with the `\\h` switch.
fn hides_result(instruction: &str) -> bool {
    let mut words = instruction.split_whitespace();
    words
        .next()
        .is_some_and(|keyword| keyword.eq_ignore_ascii_case("SEQ"))
        && words.any(|word| word.eq_ignore_ascii_case("\\h"))
}

/// The paragraph whose text holds `position`, and the offset there. A
/// position at a paragraph's end stands before its paragraph mark.
fn locate(ranges: &[Range<usize>], position: usize) -> Option<(usize, usize)> {
    let index = ranges.partition_point(|range| range.end < position);
    let range = ranges.get(index)?;
    (range.start <= position).then(|| (index, position - range.start))
}

/// Push the text of run `run` between paragraph offsets `from` and `to`; the
/// run's text starts at paragraph offset `start`.
fn push_text(
    pieces: &mut Vec<(usize, Piece)>,
    run: usize,
    text: &str,
    from: usize,
    to: usize,
    start: usize,
) {
    let from = from.saturating_sub(start).min(text.len());
    let to = to.saturating_sub(start).min(text.len());
    if let Some(slice) = text.get(from..to)
        && !slice.is_empty()
    {
        pieces.push((run, Piece::Text(slice.to_owned())));
    }
}

fn push_insert(pieces: &mut Vec<(usize, Piece)>, run: usize, insert: &Insert) {
    match insert {
        Insert::Link {
            text,
            destination,
            title,
        } if !destination.is_empty() => {
            pieces.push((run, Piece::LinkStart));
            pieces.push((run, Piece::Plain(text.clone())));
            pieces.push((
                run,
                Piece::LinkEnd {
                    destination: destination.clone(),
                    title: title.clone(),
                },
            ));
        },
        Insert::Link { text, .. } => pieces.push((run, Piece::Plain(text.clone()))),
        Insert::Note(key) => pieces.push((run, Piece::Note(*key))),
    }
}

#[cfg(test)]
mod tests {
    use super::locate;

    #[test]
    fn hidden_sequence_results_are_recognized() {
        assert!(super::hides_result("seq User_Box  \\* Arabic  \\h"));
        assert!(!super::hides_result("SEQ Figure \\* ARABIC"));
        assert!(!super::hides_result("PAGE \\h"));
    }

    #[test]
    fn locates_positions_in_paragraphs() {
        let ranges = [0..6, 7..12, 13..13];
        assert_eq!(locate(&ranges, 0), Some((0, 0)));
        assert_eq!(locate(&ranges, 6), Some((0, 6)));
        assert_eq!(locate(&ranges, 7), Some((1, 0)));
        assert_eq!(locate(&ranges, 12), Some((1, 5)));
        assert_eq!(locate(&ranges, 13), Some((2, 0)));
        assert_eq!(locate(&ranges, 14), None);
    }
}

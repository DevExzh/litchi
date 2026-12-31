//! Replace only the tokens that supplied story text. Keep the intervening
//! objects at their character positions and keep all their source bytes.

use super::{Error, Splice, encode_text};
use crate::edit::{StoryId, StoryPlaces, byte_offsets, run_transport, splice_body_ranges};
use crate::model::provenance::{StoryRun, TextProvenance};
use std::ops::Range;

pub(in crate::edit) fn header_text(
    package: &crate::Package,
    target: super::HeaderFooterParagraph,
) -> Result<&str, Error> {
    let section = target.section();
    let story = package
        .sections()
        .get(section)
        .ok_or(Error::DestinationOutOfRange("section"))?
        .headers_footers
        .iter()
        .position(|h| h.header_type == target.kind())
        .ok_or(Error::DestinationOutOfRange("header/footer"))?;
    package
        .header_paragraph_text(section, story, target.paragraph())
        .ok_or(Error::DestinationOutOfRange("header/footer paragraph"))
}

pub(super) fn between(provenance: &TextProvenance, range: Range<usize>) -> &[StoryRun] {
    let runs = &provenance.story_runs;
    let first = runs.partition_point(|r| r.range.start < range.start);
    let end = runs.partition_point(|r| r.range.end <= range.end);
    runs.get(first..end).unwrap_or_default()
}

/// A range can start inside a revision whose control precedes the range.
pub(super) fn tracked(provenance: &TextProvenance, range: Range<usize>) -> bool {
    between(provenance, range).iter().any(|run| run.tracked)
}

pub(super) fn replace(
    provenance: &TextProvenance,
    range: Range<usize>,
    mut text: &str,
    source: Option<&[u8]>,
    edits: &mut Vec<Splice>,
) -> Result<bool, Error> {
    let mut terminal_table = false;
    let runs = between(provenance, range.clone());
    // Match paragraph marks before distributing each line among text slots.
    // Additional lines belong to the last paragraph.
    let mut rest = runs;
    loop {
        let n = rest.iter().position(|r| r.line).unwrap_or(rest.len());
        let (paragraph, tail) = rest.split_at(n);
        let mark = tail.first();
        let line_end = mark.and_then(|_| text.split_once('\n'));
        let (mut line, next) = line_end.unwrap_or((text, ""));
        text = next;
        // Without an object between the runs the text keeps the formatting
        // of the first visible run.
        let visible = |r: &StoryRun| !r.hidden && !r.tracked;
        let first = paragraph.iter().position(visible);
        let last = paragraph.iter().rposition(visible);
        let between = first.zip(last).and_then(|(a, b)| {
            source?.get(paragraph.get(a)?.range.end..paragraph.get(b)?.range.start)
        });
        let last = if between.is_some_and(|between| !holds_object(between)) {
            first
        } else {
            last
        };
        let last = last
            .or_else(|| paragraph.iter().position(|r| r.range.is_empty()))
            .or_else(|| paragraph.iter().position(|r| !r.tracked));
        for (index, run) in paragraph.iter().enumerate() {
            let end = if Some(index) == last {
                line.len()
            } else if run.hidden || run.tracked {
                0
            } else {
                line.char_indices()
                    .nth(run.chars)
                    .map_or(line.len(), |(at, _)| at)
            };
            let (part, remaining) = line.split_at(end);
            line = remaining;
            let mut bytes = Vec::new();
            if !part.is_empty() {
                if run.range.is_empty() {
                    bytes.extend_from_slice(if run.hidden { br"{\v0 " } else { b"{" });
                } else if run.hidden {
                    bytes.extend_from_slice(br"{\v0 ");
                } else if run.delimiter {
                    bytes.push(b' ');
                }
                encode_text(part, true, &mut bytes)?;
                if run.hidden || run.tracked {
                    bytes.push(b'}');
                }
            }
            edits.push(Splice {
                range: run.range.clone(),
                bytes,
            });
        }
        if !line.is_empty() {
            // Empty paragraphs take their text immediately before their
            // own terminator, after any preceding table.
            let at = mark.map_or(range.end, |r| r.range.start);
            if mark.is_some_and(|r| r.tracked) || !paragraph.is_empty() {
                return Err(Error::unsupported_source(
                    "tracked changes span this paragraph, accept or reject them in Word before editing it",
                ));
            }
            let mut bytes = vec![b'{'];
            encode_text(line, true, &mut bytes)?;
            bytes.push(b'}');
            edits.push(Splice {
                range: at..at,
                bytes,
            });
        }
        let Some((mark, after)) = tail.split_first() else {
            break;
        };
        if mark.before_table && line_end.is_none() {
            if terminal_table {
                return Err(Error::unsupported_source(
                    "the story needs a paragraph break between tables, include a line feed or set each paragraph separately",
                ));
            }
            terminal_table = true;
        } else if line_end.is_none() {
            edits.push(Splice {
                range: mark.range.clone(),
                bytes: Vec::new(),
            });
        }
        rest = after;
    }
    Ok(terminal_table)
}

/// The first paragraph mark that the replacement removes, unless the story
/// holds a table or a tracked mark.
fn first_removed_mark(provenance: &TextProvenance, edits: &[Splice]) -> Option<Range<usize>> {
    let mut first = None;
    for edit in edits.iter().filter(|e| e.bytes.is_empty()) {
        let runs = &provenance.story_runs;
        let run = runs.get(runs.partition_point(|r| r.range.start < edit.range.start))?;
        if run.line && run.range == edit.range {
            if run.tracked || run.before_table {
                return None;
            }
            first.get_or_insert(run.range.clone());
        }
    }
    first
}

/// Whether `source` holds content that must keep a paragraph of its own.
fn holds_object(source: &[u8]) -> bool {
    [
        &br"\field"[..],
        br"\pict",
        br"\shp",
        br"\object",
        br"\mmath",
        br"\do",
        br"\trowd",
        br"\bkmk",
        br"\atn",
        br"\chftn",
    ]
    .iter()
    .any(|word| source.windows(word.len()).any(|w| w == *word))
}

impl crate::Package {
    /// Text of a single header or footer paragraph, excluding separately addressed cells.
    #[must_use]
    pub fn header_paragraph_text(
        &self,
        section: usize,
        story: usize,
        paragraph: usize,
    ) -> Option<&str> {
        let texts = &self.model().text_provenance().header_text;
        if let Ok(i) = texts.binary_search_by_key(&(section, story, paragraph), |(key, _)| *key) {
            return texts.get(i).map(|(_, text)| text.as_str());
        }
        let header = self.sections().get(section)?.headers_footers.get(story)?;
        header.paragraphs.get(paragraph).map(|p| p.text.as_ref())
    }

    pub(in crate::edit) fn editable_header(&self, section: usize, story: usize) -> Option<String> {
        let header = self.sections().get(section)?.headers_footers.get(story)?;
        if !StoryPlaces::has_table(self, section, story) {
            return Some(header.text());
        }
        let mut text = String::new();
        for i in 0..header.paragraphs.len() {
            if i != 0 {
                text.push('\n');
            }
            text.push_str(self.header_paragraph_text(section, story, i)?);
        }
        // A terminal row can supply an export paragraph of its own,
        // without an editable paragraph mark after it.
        if text.ends_with('\n')
            && let Some(last) = header.paragraphs.len().checked_sub(1)
            && let Some(at) = self
                .model()
                .text_provenance()
                .header_footer_paragraph((section, story, last))
                .and_then(|p| p.terminator)
            && self
                .model()
                .text_provenance()
                .story_runs
                .binary_search_by_key(&at, |r| r.range.start)
                .is_err()
        {
            text.pop();
        }
        Some(text)
    }

    /// A note containing only a table was previously reported as its cell text.
    /// Reapplying either that value or the editable text must preserve the cells.
    #[must_use]
    pub fn same_note_text(&self, index: usize, text: &str) -> bool {
        self.note_paragraph_text(index).is_some_and(|current| {
            current == text
                || (current.is_empty()
                    && self.notes().get(index).is_some_and(|n| n.content == text))
        })
    }

    /// Editable note text excluding table cells, which have their own paths.
    /// The note's full content also includes its cells for text export.
    #[must_use]
    pub fn note_paragraph_text(&self, index: usize) -> Option<&str> {
        let notes = &self.model().text_provenance().note_paragraphs;
        if let Ok(i) = notes.binary_search_by_key(&index, |(i, _)| *i) {
            return notes.get(i).map(|(_, text)| text.as_str());
        }
        self.notes().get(index).map(|note| note.content.as_ref())
    }
}

impl StoryPlaces {
    /// Return the source content of a story with its literal text replaced.
    /// Use with [StoryUpdate::Set](crate::edit::StoryUpdate::Set). Returns
    /// `None` when the story already has the requested text.
    ///
    /// # Errors
    /// Refuses an unknown story or a missing source boundary.
    pub fn replaced_text(&self, id: StoryId, text: &str) -> Result<Option<Vec<u8>>, Error> {
        let (package, content) = self.original(id)?;
        let source = package.source_bytes().ok_or(Error::PatchConflict)?;
        let p = package.model().text_provenance();
        let missing = || Error::unsupported_source("cannot locate the text of this RTF story");
        let (first, last) = match id {
            StoryId::HeaderFooter(section, story) => {
                let header = package
                    .sections()
                    .get(section)
                    .and_then(|s| s.headers_footers.get(story))
                    .ok_or_else(missing)?;
                if header.text() == text
                    || (Self::has_table(package, section, story)
                        && package.editable_header(section, story).as_deref() == Some(text))
                {
                    return Ok(None);
                }
                if header.paragraphs.is_empty() {
                    let mut bytes = source.get(content).ok_or_else(missing)?.to_vec();
                    let paragraph = crate::edit::StoryText {
                        text,
                        ..Default::default()
                    };
                    bytes.extend(paragraph.header(package)?);
                    return Ok(Some(bytes));
                }
                let find = |i| {
                    p.header_footer_paragraph((section, story, i))
                        .ok_or_else(missing)
                };
                (find(0)?, find(header.paragraphs.len().saturating_sub(1))?)
            },
            StoryId::Note(index) => {
                if package.same_note_text(index, text) {
                    return Ok(None);
                }
                let note = p.note(index).ok_or_else(missing)?;
                (note, note)
            },
        };
        let start = first
            .text
            .as_ref()
            .map(|r| r.start)
            .or(first.terminator)
            .ok_or_else(missing)?;
        let end = last
            .terminator
            .or_else(|| last.text.as_ref().map(|r| r.end))
            .ok_or_else(missing)?;
        let mut edits = Vec::new();
        let transport = run_transport(source)?;
        // The ranges are positions in the source only without a transport.
        let plain = transport.is_none().then_some(source);
        let terminal_table = replace(p, start..end, text, plain, &mut edits)?;
        if matches!(id, StoryId::HeaderFooter(..))
            && let Some(at) = last.terminator
        {
            let last_mark = p
                .story_runs
                .get(p.story_runs.partition_point(|r| r.range.start < at))
                .filter(|r| r.range.start == at && r.line);
            if let Some(mark) = last_mark.filter(|_| terminal_table) {
                // The preceding paragraph already has its terminating mark.
                edits.push(Splice {
                    range: mark.range.clone(),
                    bytes: Vec::new(),
                });
            } else if let Some(mark) = last_mark.filter(|m| !m.tracked)
                && let Some(kept) = first_removed_mark(p, &edits)
                && plain
                    .and_then(|s| s.get(kept.end..mark.range.start))
                    .is_some_and(|between| !holds_object(between))
            {
                // The new last line keeps its own mark, and with it the
                // formatting of its paragraph.
                edits.retain(|e| e.range != kept);
                edits.push(Splice {
                    range: mark.range.clone(),
                    bytes: Vec::new(),
                });
            } else if last_mark.is_none() && text.ends_with('\n') {
                // One mark terminates the final empty paragraph.
                edits.push(Splice {
                    range: at..at,
                    bytes: br"\par".to_vec(),
                });
            }
        }
        if let Some(input) = transport {
            byte_offsets(
                &input,
                edits
                    .iter_mut()
                    .flat_map(|s| [&mut s.range.start, &mut s.range.end]),
            )?;
        }
        let mut patches = Vec::new();
        for edit in edits {
            if edit.range.start < content.start || edit.range.end > content.end {
                return Err(missing());
            }
            patches.push((
                edit.range.start - content.start..edit.range.end - content.start,
                edit.bytes,
            ));
        }
        splice_body_ranges(
            source.get(content).ok_or_else(missing)?,
            &patches,
            package.limits(),
        )
        .map(Some)
    }
}

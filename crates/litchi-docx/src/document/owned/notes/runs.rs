//! The runs of one note that direct formatting applies to, with the
//! paragraph style, text and namespace scope each needs for a property
//! splice.

use super::{Error, NoteKind, Refusal, Result};
use crate::namespace::{NamespaceBindings, NamespaceCapture, is_wordprocessing_namespace};
use litchi_core::xml::ReaderOrigin;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::{Namespace, NamespaceResolver, ResolveResult};
use quick_xml::reader::NsReader;
use std::ops::Range;
use std::sync::Arc;

pub(super) const fn complex() -> Error {
    Error::Refused {
        position: 0,
        reason: Refusal::ComplexContent,
    }
}

pub(super) const MARKUP_COMPATIBILITY: &[u8] =
    b"http://schemas.openxmlformats.org/markup-compatibility/2006";

/// A paragraph of the note, at any depth.
struct Paragraph {
    /// A paragraph of the note itself rather than of nested content.
    direct: bool,
    style: Option<Arc<str>>,
    /// Paragraph properties whose style cannot be read as one value.
    uncertain: bool,
}

/// A run of the note that is not nested in another run.
pub(super) struct Run {
    pub range: Range<usize>,
    pub bindings: NamespaceBindings,
    /// A run of a paragraph of the note itself, which a text replacement
    /// keeps or removes.
    direct: bool,
    /// A WordprocessingML run.
    pub word: bool,
    paragraph: Option<usize>,
    mark: bool,
    /// The run holds a text element, even an empty one.
    holds_text: bool,
    /// The local names of the elements inside compatibility blocks of the
    /// run's properties, which a consumer may select over direct ones.
    pub alternatives: Vec<Box<[u8]>>,
    /// The characters of its text elements.
    pub text: String,
}

#[derive(Default)]
pub(super) struct Note {
    paragraphs: Vec<Paragraph>,
    pub runs: Vec<Run>,
}

impl Note {
    /// The runs formatting applies to: every run holding text and every
    /// run of the note's own paragraphs, which includes the run a text
    /// replacement keeps, but never the reference mark's run.
    pub(super) fn targets(&self) -> impl Iterator<Item = &Run> {
        self.runs
            .iter()
            .filter(|run| !run.mark && (run.holds_text || run.direct))
    }

    /// The style of the run's paragraph; `Err` when it cannot be read as
    /// one value.
    pub(super) fn paragraph_style(&self, run: &Run) -> Result<Option<&str>> {
        match run.paragraph.map(|at| &self.paragraphs[at]) {
            Some(paragraph) if paragraph.uncertain => Err(complex()),
            Some(paragraph) => Ok(paragraph.style.as_deref()),
            None => Ok(None),
        }
    }
}

enum Frame {
    Outside,
    Note,
    Paragraph(usize),
    ParagraphProperties(usize),
    /// Content inside the note that may hold paragraphs or runs.
    Container,
    Run(usize),
    RunProperties(usize),
    /// Inside a compatibility block of a run's properties.
    Alternative(usize),
    Text(usize),
    Skip,
}

struct Scan {
    kind: NoteKind,
    note: Note,
    frames: Vec<Frame>,
    scopes: NamespaceCapture,
}

impl Scan {
    fn paragraph(&self) -> Option<usize> {
        self.frames.iter().rev().find_map(|frame| match frame {
            Frame::Paragraph(at) => Some(*at),
            _ => None,
        })
    }

    fn open(
        &mut self,
        tag: &BytesStart<'_>,
        resolver: &NamespaceResolver,
        range: Range<usize>,
    ) -> Result<Frame> {
        let local = tag.local_name();
        let local = local.as_ref();
        let resolved = resolver.resolve_element(tag.name()).0;
        let word = is_wordprocessing_namespace(&resolved);
        let compatibility = matches!(
            resolved,
            ResolveResult::Bound(Namespace(uri)) if uri == MARKUP_COMPATIBILITY
        );
        Ok(match self.frames.last().unwrap_or(&Frame::Outside) {
            Frame::Outside | Frame::Skip | Frame::Text(_) => Frame::Skip,
            // The text replacement finds the note's own paragraphs and
            // their runs by local name.
            parent @ (Frame::Note | Frame::Container | Frame::Paragraph(_))
                if local == b"r"
                    && (word
                        || matches!(parent, Frame::Paragraph(at) if self.note.paragraphs[*at].direct)) =>
            {
                let paragraph = self.paragraph();
                let direct =
                    matches!(parent, Frame::Paragraph(at) if self.note.paragraphs[*at].direct);
                self.note.runs.push(Run {
                    range,
                    bindings: self.scopes.capture(resolver)?,
                    direct,
                    word,
                    paragraph,
                    mark: false,
                    holds_text: false,
                    alternatives: Vec::new(),
                    text: String::new(),
                });
                Frame::Run(self.note.runs.len() - 1)
            },
            parent @ (Frame::Note | Frame::Container)
                if local == b"p" && (word || matches!(parent, Frame::Note)) =>
            {
                self.note.paragraphs.push(Paragraph {
                    direct: matches!(parent, Frame::Note),
                    style: None,
                    uncertain: false,
                });
                Frame::Paragraph(self.note.paragraphs.len() - 1)
            },
            Frame::Paragraph(at) if word && local == b"pPr" => Frame::ParagraphProperties(*at),
            Frame::Note | Frame::Container | Frame::Paragraph(_) => Frame::Container,
            Frame::ParagraphProperties(at) => {
                let paragraph = &mut self.note.paragraphs[*at];
                if word && local == b"pStyle" {
                    paragraph.uncertain |= paragraph.style.is_some();
                    paragraph.style = crate::namespace::word_attribute_value(
                        tag,
                        b"val",
                        tag.decoder(),
                        resolver,
                    )
                    .map_err(|_| complex())?
                    .map(Arc::from);
                } else if compatibility && local == b"AlternateContent" {
                    paragraph.uncertain = true;
                }
                Frame::Skip
            },
            Frame::Run(at) => {
                let run = &mut self.note.runs[*at];
                // The mark and the properties are recognized by local name,
                // as the text replacement does.
                if local == self.kind.mark().as_bytes() {
                    run.mark = true;
                    Frame::Skip
                } else if local == b"rPr" {
                    Frame::RunProperties(*at)
                } else if word && local == b"t" {
                    run.holds_text = true;
                    Frame::Text(*at)
                } else {
                    Frame::Skip
                }
            },
            Frame::RunProperties(at) if compatibility && local == b"AlternateContent" => {
                Frame::Alternative(*at)
            },
            Frame::RunProperties(_) => Frame::Skip,
            Frame::Alternative(at) => {
                if !compatibility {
                    self.note.runs[*at].alternatives.push(local.into());
                }
                Frame::Alternative(*at)
            },
        })
    }

    fn text(&mut self, event: &Event<'_>) -> Result<()> {
        let Some(Frame::Text(at)) = self.frames.last() else {
            return Ok(());
        };
        let text = &mut self.note.runs[*at].text;
        match event {
            Event::Text(content) => {
                text.push_str(&content.xml10_content().map_err(|_| complex())?);
            },
            Event::CData(data) => {
                text.push_str(&data.xml10_content().map_err(|_| complex())?);
            },
            Event::GeneralRef(reference) => {
                if let Ok(Some(character)) = reference.resolve_char_ref() {
                    text.push(character);
                } else {
                    // A named entity stands for punctuation, which takes no
                    // script decision.
                    text.push('&');
                }
            },
            _ => {},
        }
        Ok(())
    }
}

impl Note {
    /// The runs of the note element that starts at byte `start` of the
    /// notes part `xml`.
    pub(super) fn scan(xml: &[u8], kind: NoteKind, start: usize) -> Result<Self> {
        let origin = ReaderOrigin::of(xml);
        let offset = |position| origin.offset(position).ok_or_else(complex);
        let mut reader = NsReader::from_reader(xml);
        let mut scan = Scan {
            kind,
            note: Note::default(),
            frames: Vec::new(),
            scopes: NamespaceCapture::default(),
        };
        let mut found = false;
        loop {
            let begin = offset(reader.buffer_position())?;
            let event = reader.read_event().map_err(|_| complex())?;
            let end = offset(reader.buffer_position())?;
            match &event {
                Event::Start(tag) | Event::Empty(tag) => {
                    if scan.frames.len() >= 256 {
                        return Err(complex());
                    }
                    let frame = if begin == start {
                        found = true;
                        Frame::Note
                    } else {
                        scan.open(tag, reader.resolver(), begin..end)?
                    };
                    if matches!(event, Event::Start(_)) {
                        scan.frames.push(frame);
                    }
                },
                Event::End(_) => {
                    if let Some(Frame::Run(at)) = scan.frames.pop() {
                        scan.note.runs[at].range.end = end;
                    }
                },
                Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) => scan.text(&event)?,
                Event::DocType(_) => return Err(complex()),
                Event::Eof => break,
                _ => {},
            }
        }
        if !found {
            return Err(complex());
        }
        Ok(scan.note)
    }
}

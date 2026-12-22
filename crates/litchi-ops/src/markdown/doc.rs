//! DOC inline projection: a paragraph's runs as Markdown pieces, with
//! fields, hyperlinks, note references and pictures placed by character
//! position.
//!
//! A field ([MS-DOC] 2.8.25 `PlcFld`) shows its cached result: the
//! characters between its begin mark (0x13) and its separator (0x14) are the
//! instruction and are not shown. A field without a separator has no
//! result: a `MACROBUTTON` or `GOTOBUTTON` field shows its button text, a
//! `SYMBOL` field its character, an `EQ` field, which Word draws from its
//! instruction, is refused, and any other field shows the objects its
//! instruction holds and none of its text. A `SYMBOL` or `EQ` field whose
//! stored result is empty is read the same way. A
//! `HYPERLINK` field whose result ends in its paragraph becomes a Markdown
//! link around the result. A footnote or endnote reference character (0x02)
//! becomes a note reference, an inline picture character (0x01) its picture,
//! and a floating-shape anchor (0x08) the pictures it anchors.

use std::borrow::Cow;
use std::collections::HashMap;
use std::io::Read as _;

use litchi_doc::body_text::Story;
use litchi_doc::writer::PictureKind as Kind;

use super::inline::{EmbeddedImage, ImageBudget, NoteKey, Piece};
use super::unrepresentable;
use crate::Result;

/// The document-wide tables the DOC projection reads.
pub(super) struct DocContext<'d> {
    document: &'d litchi_doc::Document,
    /// Main-story `HYPERLINK` fields by the position of their begin mark.
    links: HashMap<u32, Link>,
    /// Note references by main-story position.
    notes: HashMap<u32, NoteKey>,
    /// Where each note's text starts in its story, sorted, per story.
    footnote_starts: Vec<(u32, NoteKey)>,
    endnote_starts: Vec<(u32, NoteKey)>,
    footnote_story: Option<litchi_doc::CpRange>,
    endnote_story: Option<litchi_doc::CpRange>,
    /// What the export may spend on its pictures.
    images: &'d ImageBudget,
}

/// A hyperlink field's Markdown destination.
struct Link {
    destination: String,
    title: Option<String>,
    /// The position of the field's end mark.
    end: u32,
}

/// A field the projection is inside.
struct Frame<'c> {
    /// Whether its instruction is being read.
    instruction: bool,
    /// The link it makes, when it is a hyperlink that ends in the paragraph.
    link: Option<&'c Link>,
    /// Whether its link was opened.
    opened: bool,
    /// What its instruction holds, kept until the field shows whether it
    /// has a result: a field without a separator can show part of it.
    held: Vec<(usize, Held)>,
    /// For a field that draws its text from its instruction, the
    /// instruction and how many pieces its parent held at its separator:
    /// an empty result shows what the instruction draws.
    drawn: Option<(String, usize)>,
    /// Position of the picture in this EMBED field's equation result.
    equation_preview: Option<u32>,
}

impl<'d> DocContext<'d> {
    /// Read the fields, notes and story ranges of `document`.
    ///
    /// The field table and the endnotes are read leniently: a document whose
    /// field table cannot be read still hides field instructions, and one
    /// whose endnotes cannot be read keeps their text in the body.
    pub(super) fn new(document: &'d litchi_doc::Document, images: &'d ImageBudget) -> Result<Self> {
        let mut links = HashMap::new();
        if let Ok(fields) = document.fields() {
            for field in fields {
                if field.field.story != litchi_doc::FieldStory::Main
                    || field.field.field_type != litchi_doc::FieldType::Hyperlink
                {
                    continue;
                }
                if let Some(link) = hyperlink(&field) {
                    links.insert(field.field.start_cp, link);
                }
            }
        }
        let mut notes = HashMap::new();
        let mut footnote_starts = Vec::new();
        for (index, note) in document.footnotes()?.iter().enumerate() {
            let key = NoteKey::Footnote(note_number(index));
            notes.insert(note.reference_position, key);
            if let Some(start) = first_position(note) {
                footnote_starts.push((start, key));
            }
        }
        let mut endnote_starts = Vec::new();
        if let Ok(endnotes) = document.endnotes() {
            for (index, note) in endnotes.iter().enumerate() {
                let key = NoteKey::Endnote(note_number(index));
                notes.insert(note.reference_position, key);
                if let Some(start) = first_position(note) {
                    endnote_starts.push((start, key));
                }
            }
        }
        footnote_starts.sort_unstable();
        endnote_starts.sort_unstable();
        Ok(Self {
            document,
            links,
            notes,
            footnote_starts,
            endnote_starts,
            footnote_story: document.story_range(Story::Footnote).ok().flatten(),
            endnote_story: document.story_range(Story::Endnote).ok().flatten(),
            images,
        })
    }

    /// The note whose text holds the element starting at `cp`, if any: such
    /// an element is written in the note's definition, not in the body.
    pub(super) fn note_at(&self, cp: u32) -> Option<NoteKey> {
        let owner = |story: Option<litchi_doc::CpRange>, starts: &[(u32, NoteKey)]| {
            story.filter(|story| story.contains(cp))?;
            let index = starts.partition_point(|(start, _)| *start <= cp);
            index.checked_sub(1).map(|index| starts[index].1)
        };
        owner(self.footnote_story, &self.footnote_starts)
            .or_else(|| owner(self.endnote_story, &self.endnote_starts))
    }

    /// Every note, footnotes first, in reference order.
    pub(super) fn note_keys(&self) -> impl Iterator<Item = NoteKey> + '_ {
        self.footnote_starts
            .iter()
            .chain(&self.endnote_starts)
            .map(|(_, key)| *key)
    }

    /// The picture `image` as Markdown: its bytes as a `data:` URI of its
    /// MIME type, a deflated metafile inflated first ([MS-ODRAW] 2.2.31),
    /// and a device-independent bitmap given its BMP file header. A picture
    /// of another kind, whose bytes cannot be read or inflated, or past the
    /// export's image budget, is its placeholder.
    fn image(&self, image: &litchi_doc::Image) -> EmbeddedImage {
        let alt = self
            .document
            .image_description(image)
            .ok()
            .flatten()
            .unwrap_or_default();
        let Ok(file) = self.document.image_data(image) else {
            return EmbeddedImage::placeholder(alt);
        };
        let Ok(data) = file.data() else {
            return EmbeddedImage::placeholder(alt);
        };
        let title = file
            .name()
            .map(str::to_owned)
            .filter(|name| !name.is_empty());
        let kind = file.kind();
        let mime = match kind {
            Kind::Png => "image/png",
            Kind::Jpeg | Kind::CmykJpeg => "image/jpeg",
            Kind::Tiff => "image/tiff",
            Kind::Emf => "image/x-emf",
            Kind::Wmf => "image/x-wmf",
            Kind::Pict => "image/x-pict",
            Kind::Dib => "image/bmp",
            Kind::Error | Kind::Unknown | Kind::Other(_) => {
                return EmbeddedImage::placeholder(alt);
            },
        };
        let compressed = kind.is_meta() && is_zlib(data);
        // The same WMF payload can be shown in different OfficeArt frames.
        // Include the frame in the cache key only when restoring it.
        #[cfg(feature = "images")]
        let blip = (kind == Kind::Wmf
            && self
                .images
                .export
                .is_some_and(|e| e.external_images || e.convert_image.is_some()))
        .then(|| file.blip().ok())
        .flatten();
        #[cfg(feature = "images")]
        let frame = blip.as_ref().and_then(|blip| blip.meta());
        let source = data;
        #[cfg(feature = "images")]
        let source = frame.map_or(source, |meta| meta.record().data());
        self.images.image(alt, title, mime, source, |budget, _| {
            let bytes = match kind {
                Kind::Dib => Cow::Owned(bmp(data)?),
                _ if compressed => {
                    let size = usize::try_from(file.blip().ok()?.meta()?.header().size).ok()?;
                    if !budget.spend(size) {
                        return None;
                    }
                    Cow::Owned(inflate(data, size)?)
                },
                _ => Cow::Borrowed(data),
            };
            #[cfg(feature = "images")]
            if let Some(meta) = frame
                && let Ok(Cow::Owned(framed)) = litchi_imgconv::wmf_with_header(
                    meta,
                    Cow::Borrowed(&bytes),
                    &Default::default(),
                )
            {
                return Some(Cow::Owned(framed));
            }
            Some(bytes)
        })
    }

    fn omit_empty(&self) -> bool {
        self.images.export.is_some_and(|e| e.omit_empty)
    }

    /// Project `paragraph` into pieces, each with the index of its run in
    /// the runs returned beside them.
    ///
    /// The field stack starts empty in each paragraph: a field whose
    /// instruction runs past its paragraph mark is not shown after it, and
    /// its instruction is not shown before it. Word ends an instruction in
    /// its paragraph, so this only affects damaged field structures.
    pub(super) fn project<'p>(
        &self,
        paragraph: &'p litchi_doc::Paragraph,
    ) -> Result<(&'p [litchi_doc::Run], Vec<(usize, Piece)>, bool)> {
        let runs = paragraph.iter_runs().as_slice();
        let paragraph_end = paragraph.cp_range().map(litchi_doc::CpRange::end);
        let mut output: Vec<(usize, Held)> = Vec::new();
        let mut stack: Vec<Frame<'_>> = Vec::new();
        let mut link_open = false;
        let mut deferred_notes = Vec::new();

        for (index, run) in runs.iter().enumerate() {
            if let Some(latex) = run.mtef_equation_latex() {
                // The separator names the OLE storage. The following picture
                // character is its result, and both belong to this field.
                if self.images.export.is_some_and(|e| e.omit_preview(latex))
                    && run.text()? == "\u{14}"
                    && let Some(frame) = stack.last_mut()
                    && frame.instruction
                    && super::inline::field_keyword(&held_text(&frame.held)) == "EMBED"
                {
                    frame.equation_preview = run.cp_range().map(litchi_doc::CpRange::end);
                }
                sink(&mut stack, &mut output).push((index, Held::Piece(Piece::Run)));
                continue;
            }
            let properties = run.properties();
            if properties.is_spec && properties.symbol.is_some() {
                let text = run.displayed_text().into_owned();
                sink(&mut stack, &mut output).push((index, Held::Piece(Piece::Text(text))));
                continue;
            }
            let mut position = run.cp_range().map(litchi_doc::CpRange::start);
            let mut text = String::new();
            let mut inline_pictures = 0usize;
            for character in run.text()?.chars() {
                let here = position;
                position = position.and_then(|cp| {
                    u32::try_from(character.len_utf16())
                        .ok()
                        .and_then(|width| cp.checked_add(width))
                });
                // A field whose end mark is missing from the text still ends
                // where the field table says: close its link there. Fields
                // nested in it keep their frames, which their own end marks
                // close.
                if link_open
                    && character != '\u{15}'
                    && let Some(cp) = here
                    && let Some(at) = stack.iter().position(|frame| {
                        frame.opened && frame.link.is_some_and(|link| cp >= link.end)
                    })
                {
                    flush(&mut text, &mut stack, &mut output, index);
                    let frame = stack.remove(at);
                    link_open = false;
                    if let Some(link) = frame.link {
                        output.push((index, Held::Piece(link_end(link))));
                    }
                    output.extend(
                        deferred_notes
                            .drain(..)
                            .map(|key| (index, Held::Piece(Piece::Note(key)))),
                    );
                }
                let hidden = stack.iter().any(|frame| frame.instruction);
                match character {
                    '\u{13}' => {
                        flush(&mut text, &mut stack, &mut output, index);
                        let link = here
                            .and_then(|cp| self.links.get(&cp))
                            .filter(|link| paragraph_end.is_some_and(|end| link.end < end));
                        stack.push(Frame {
                            instruction: true,
                            link,
                            opened: false,
                            held: Vec::new(),
                            drawn: None,
                            equation_preview: None,
                        });
                    },
                    '\u{14}' => {
                        flush(&mut text, &mut stack, &mut output, index);
                        let Some(frame) = stack.last_mut() else {
                            continue;
                        };
                        if frame.instruction {
                            // The instruction is not shown: the result is.
                            frame.instruction = false;
                            let instruction = held_text(&std::mem::take(&mut frame.held));
                            let keyword = super::inline::field_keyword(&instruction);
                            if keyword == "SYMBOL"
                                || super::inline::draws_from_instruction(&keyword)
                            {
                                let shown = sink(&mut stack, &mut output).len();
                                if let Some(frame) = stack.last_mut() {
                                    frame.drawn = Some((instruction, shown));
                                }
                            }
                        }
                        if !stack.iter().any(|frame| frame.instruction)
                            && !link_open
                            && let Some(frame) = stack.last_mut()
                            && frame.link.is_some()
                        {
                            frame.opened = true;
                            link_open = true;
                            output.push((index, Held::Piece(Piece::LinkStart)));
                        }
                    },
                    '\u{15}' => {
                        flush(&mut text, &mut stack, &mut output, index);
                        let Some(frame) = stack.pop() else {
                            continue;
                        };
                        if frame.opened
                            && let Some(link) = frame.link
                        {
                            link_open = false;
                            output.push((index, Held::Piece(link_end(link))));
                            output.extend(
                                deferred_notes
                                    .drain(..)
                                    .map(|key| (index, Held::Piece(Piece::Note(key)))),
                            );
                        } else if frame.instruction {
                            let shown = unseparated(frame.held)?;
                            sink(&mut stack, &mut output).extend(shown);
                        } else if let Some((instruction, shown)) = frame.drawn {
                            // A field Word draws whose stored result is empty.
                            let destination = sink(&mut stack, &mut output);
                            if destination.len() == shown {
                                destination.extend(drawn(&instruction, index)?);
                            }
                        }
                    },
                    '\u{1}' if properties.is_spec => {
                        flush(&mut text, &mut stack, &mut output, index);
                        if let Some(image) = run.image() {
                            if inline_pictures > 0 {
                                if hidden {
                                    continue;
                                }
                                return Err(unrepresentable(
                                    "Markdown export cannot place several DOC pictures that share one run",
                                ));
                            }
                            inline_pictures += 1;
                            if here.is_some()
                                && stack
                                    .last()
                                    .is_some_and(|frame| frame.equation_preview == here)
                            {
                                continue;
                            }
                            sink(&mut stack, &mut output).push((index, Held::Picture(*image)));
                        }
                    },
                    '\u{2}' if properties.is_spec => {
                        flush(&mut text, &mut stack, &mut output, index);
                        if let Some(key) = here.and_then(|cp| self.notes.get(&cp)) {
                            if link_open && !hidden {
                                deferred_notes.push(*key);
                            } else {
                                sink(&mut stack, &mut output)
                                    .push((index, Held::Piece(Piece::Note(*key))));
                            }
                        }
                    },
                    '\u{8}' if properties.is_spec => {
                        flush(&mut text, &mut stack, &mut output, index);
                        let floating = here
                            .and_then(|cp| self.document.floating_images_at(cp).ok())
                            .unwrap_or_default();
                        let destination = sink(&mut stack, &mut output);
                        if floating.is_empty() {
                            if inline_pictures == 0
                                && let Some(image) = run.image()
                            {
                                inline_pictures += 1;
                                destination.push((index, Held::Picture(*image)));
                            }
                        } else {
                            destination.extend(
                                floating
                                    .into_iter()
                                    .map(|image| (index, Held::Picture(image))),
                            );
                        }
                    },
                    '\x0b' => text.push('\n'),
                    // Link labels and button text taken from a field instruction are inline.
                    '\x0c' | '\x0e' if link_open || hidden => text.push('\n'),
                    '\x0c' | '\x0e' => {
                        flush(&mut text, &mut stack, &mut output, index);
                        output.push((index, Held::Piece(Piece::Break)));
                    },
                    '\0' if properties.is_spec => {},
                    other => text.push(other),
                }
            }
            flush(&mut text, &mut stack, &mut output, index);
        }
        if link_open {
            return Err(super::invariant(
                "a DOC hyperlink that ends in its paragraph was not closed",
            ));
        }
        // The instruction of a field still open at the paragraph mark is
        // not shown.
        let last = runs.len().saturating_sub(1);
        output.extend(
            deferred_notes
                .into_iter()
                .map(|key| (last, Held::Piece(Piece::Note(key)))),
        );
        let mut pieces = Vec::with_capacity(output.len());
        let mut link_start = 0;
        let had_content = !output.is_empty();
        for (index, held) in output {
            let piece = match held {
                Held::Picture(image) => Piece::Image(self.image(&image)),
                Held::Piece(piece) => piece,
            };
            // Drop empty links before the cell writer adds Markdown or HTML delimiters.
            if self.omit_empty() {
                match &piece {
                    Piece::Image(image) if image.is_empty() => continue,
                    Piece::LinkStart => link_start = pieces.len(),
                    Piece::LinkEnd { .. }
                        if pieces[link_start..].iter().all(|(_, p)| match p {
                            Piece::LinkStart => true,
                            Piece::Text(text) | Piece::Plain(text) => text.trim().is_empty(),
                            _ => false,
                        }) =>
                    {
                        pieces.truncate(link_start);
                        continue;
                    },
                    _ => {},
                }
            }
            pieces.push((index, piece));
        }
        let omitted = had_content && pieces.is_empty();
        Ok((runs, pieces, omitted))
    }
}

/// A projected piece, with pictures not read until the projection knows
/// they are shown.
enum Held {
    Piece(Piece),
    Picture(litchi_doc::Image),
}

/// Where the projection puts what it reads next: the held instruction of
/// the innermost field whose instruction is being read, else the output.
fn sink<'a>(
    stack: &'a mut [Frame<'_>],
    output: &'a mut Vec<(usize, Held)>,
) -> &'a mut Vec<(usize, Held)> {
    match stack.iter_mut().rev().find(|frame| frame.instruction) {
        Some(frame) => &mut frame.held,
        None => output,
    }
}

/// Put the text read so far of run `index` where it belongs.
fn flush(
    text: &mut String,
    stack: &mut [Frame<'_>],
    output: &mut Vec<(usize, Held)>,
    index: usize,
) {
    if !text.is_empty() {
        sink(stack, output).push((index, Held::Piece(Piece::Text(std::mem::take(text)))));
    }
}

/// What a field without a separator shows, from its instruction `held`.
///
/// Such a field has no cached result. A `MACROBUTTON` or `GOTOBUTTON`
/// field shows its button text, the instruction after its two leading
/// words (ECMA-376 Part 1 §17.16.5.23 and §17.16.5.34 define the
/// arguments), and a `SYMBOL` field its character; an `EQ` field, which
/// Word draws from its instruction, is refused. Any other field shows the
/// objects its instruction holds, such as an `EMBED` field's equation,
/// and none of its text.
fn unseparated(held: Vec<(usize, Held)>) -> Result<Vec<(usize, Held)>> {
    let keyword = held
        .iter()
        .find_map(|(_, held)| match held {
            Held::Piece(Piece::Text(text)) if !text.trim().is_empty() => {
                Some(super::inline::field_keyword(text))
            },
            _ => None,
        })
        .unwrap_or_default();
    match keyword.as_str() {
        "MACROBUTTON" | "GOTOBUTTON" => Ok(after_words(held, 2)),
        "SYMBOL" => drawn(
            &held_text(&held),
            held.first().map_or(0, |(index, _)| *index),
        ),
        keyword if super::inline::draws_from_instruction(keyword) => drawn(&held_text(&held), 0),
        // The instruction's text is not shown; an object it holds, such
        // as the equation of an `EMBED` field, is.
        _ => Ok(held
            .into_iter()
            .filter(|(_, held)| !matches!(held, Held::Piece(Piece::Text(_))))
            .collect()),
    }
}

/// The text of the instruction `held`.
fn held_text(held: &[(usize, Held)]) -> String {
    held.iter()
        .filter_map(|(_, held)| match held {
            Held::Piece(Piece::Text(text)) => Some(text.as_str()),
            _ => None,
        })
        .collect()
}

/// What a field shows that Word draws from its `instruction` when it has
/// no result, in run `index`: the character of a `SYMBOL` field. An `EQ`
/// field, or a `SYMBOL` field whose character cannot be read, is refused.
fn drawn(instruction: &str, index: usize) -> Result<Vec<(usize, Held)>> {
    let keyword = super::inline::field_keyword(instruction);
    if keyword == "SYMBOL"
        && let Some(text) = super::inline::symbol_field_text(instruction)
    {
        return Ok(vec![(index, Held::Piece(Piece::Text(text)))]);
    }
    Err(unrepresentable(format!(
        "Markdown export cannot show a DOC {keyword} field, which draws its text from its instruction"
    )))
}

/// `held` without its first `words` whitespace-separated words and the
/// whitespace after them.
fn after_words(held: Vec<(usize, Held)>, words: usize) -> Vec<(usize, Held)> {
    let mut remaining = words;
    let mut in_word = false;
    let mut shown = Vec::new();
    for (index, piece) in held {
        if !shown.is_empty() {
            shown.push((index, piece));
            continue;
        }
        match piece {
            Held::Piece(Piece::Text(text)) => {
                let mut start = None;
                for (at, character) in text.char_indices() {
                    if character.is_whitespace() {
                        if in_word {
                            in_word = false;
                            remaining = remaining.saturating_sub(1);
                        }
                    } else if remaining == 0 {
                        start = Some(at);
                        break;
                    } else {
                        in_word = true;
                    }
                }
                if let Some(at) = start {
                    shown.push((index, Held::Piece(Piece::Text(text[at..].to_owned()))));
                }
            },
            // A picture or other piece as the button.
            other if remaining == 0 => shown.push((index, other)),
            _ => {},
        }
    }
    shown
}

/// The 1-based number of the note at `index` in reference order.
fn note_number(index: usize) -> u32 {
    u32::try_from(index).map_or(u32::MAX, |index| index.saturating_add(1))
}

/// Where a note's text starts in its story.
fn first_position(note: &litchi_doc::Footnote) -> Option<u32> {
    note.paragraphs
        .first()
        .and_then(litchi_doc::Paragraph::cp_range)
        .map(litchi_doc::CpRange::start)
}

/// The link a `HYPERLINK` field makes: its target, then `#` and its
/// bookmark, with its screen tip as the title. A field with neither target
/// nor bookmark makes no link, and its result shows as text.
fn hyperlink(field: &litchi_doc::FieldText) -> Option<Link> {
    let parsed = field.hyperlink_field().or_else(|| {
        // Producers leave stray control characters (an object anchor, a
        // revision mark) in the instruction; read it without them.
        let mut clean = field.clone();
        clean
            .instruction
            .retain(|character| !character.is_control());
        clean.hyperlink_field()
    })?;
    let mut destination = String::new();
    if let Some(target) = parsed.external_target() {
        destination.push_str(target);
    }
    if let Some(bookmark) = parsed.bookmark() {
        destination.push('#');
        destination.push_str(bookmark);
    }
    if destination.is_empty() {
        return None;
    }
    Some(Link {
        destination: litchi_markdown::escape::link_destination(&destination).into_owned(),
        title: parsed.screen_tip().map(str::to_owned),
        end: field.field.end_cp,
    })
}

fn link_end(link: &Link) -> Piece {
    Piece::LinkEnd {
        destination: link.destination.clone(),
        title: link.title.clone(),
    }
}

/// Whether `data` starts with a zlib stream header (RFC 1950 2.2): deflate
/// with a header checksum that is a multiple of 31. No metafile signature
/// (EMF, WMF, placeable WMF) has this form.
fn is_zlib(data: &[u8]) -> bool {
    matches!(data, [first, second, ..]
        if first & 0x0F == 8 && (u16::from(*first) << 8 | u16::from(*second)) % 31 == 0)
}

/// The zlib stream `data` inflated to at most `size` bytes.
fn inflate(data: &[u8], size: usize) -> Option<Vec<u8>> {
    if size == 0 {
        return None;
    }
    let mut output = Vec::new();
    output.try_reserve_exact(size).ok()?;
    flate2::read::ZlibDecoder::new(data)
        .take(u64::try_from(size).ok()?)
        .read_to_end(&mut output)
        .ok()?;
    (!output.is_empty()).then_some(output)
}

/// A BMP file of the packed device-independent bitmap `dib`: the 14-byte
/// `BITMAPFILEHEADER` in front of it.
fn bmp(dib: &[u8]) -> Option<Vec<u8>> {
    let read_u32 = |at: usize| {
        dib.get(at..at + 4)
            .and_then(|bytes| bytes.try_into().ok())
            .map(u32::from_le_bytes)
    };
    let header = read_u32(0)?;
    if header < 12 {
        return None;
    }
    let (bit_count, compression, used) = if header == 12 {
        // BITMAPCOREHEADER: 3-byte palette entries.
        (
            u32::from(u16::from_le_bytes(dib.get(10..12)?.try_into().ok()?)),
            0,
            0,
        )
    } else {
        (
            u32::from(u16::from_le_bytes(dib.get(14..16)?.try_into().ok()?)),
            read_u32(16)?,
            read_u32(32)?,
        )
    };
    let entries = if used != 0 {
        used
    } else if bit_count <= 8 {
        1u32.checked_shl(bit_count)?
    } else {
        0
    };
    let entry_size = if header == 12 { 3 } else { 4 };
    // BI_BITFIELDS with a BITMAPINFOHEADER: three colour masks follow it.
    let masks = if header == 40 && compression == 3 {
        12
    } else {
        0
    };
    let offset = 14u32
        .checked_add(header)?
        .checked_add(masks)?
        .checked_add(entries.checked_mul(entry_size)?)?;
    let total = u32::try_from(dib.len()).ok()?.checked_add(14)?;
    if offset > total {
        return None;
    }
    let mut bytes = Vec::new();
    bytes.try_reserve_exact(dib.len().checked_add(14)?).ok()?;
    bytes.extend_from_slice(b"BM");
    bytes.extend_from_slice(&total.to_le_bytes());
    bytes.extend_from_slice(&[0; 4]);
    bytes.extend_from_slice(&offset.to_le_bytes());
    bytes.extend_from_slice(dib);
    Some(bytes)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn bmp_header_counts_the_palette() {
        let mut dib = vec![0u8; 40];
        dib[0] = 40;
        dib[14] = 8;
        dib.extend_from_slice(&[0; 1024 + 4]);
        let file = bmp(&dib).expect("a BMP");
        assert_eq!(&file[..2], b"BM");
        assert_eq!(
            u32::from_le_bytes(file[10..14].try_into().unwrap()),
            14 + 40 + 1024
        );
        assert_eq!(
            u32::from_le_bytes(file[2..6].try_into().unwrap()) as usize,
            file.len()
        );
    }

    #[test]
    fn inflate_is_bounded_by_the_declared_size() {
        use std::io::Write as _;
        let mut encoder =
            flate2::write::ZlibEncoder::new(Vec::new(), flate2::Compression::default());
        encoder.write_all(&[7u8; 100]).unwrap();
        let stream = encoder.finish().unwrap();
        assert_eq!(inflate(&stream, 10).as_deref(), Some(&[7u8; 10][..]));
        assert_eq!(inflate(&stream, 1000).map(|bytes| bytes.len()), Some(100));
        assert_eq!(inflate(b"not zlib", 10), None);
    }
}

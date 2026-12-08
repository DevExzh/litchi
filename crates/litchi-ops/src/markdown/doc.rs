//! DOC inline projection: a paragraph's runs as Markdown pieces, with
//! fields, hyperlinks, note references and pictures placed by character
//! position.
//!
//! A field ([MS-DOC] 2.8.25 `PlcFld`) shows its cached result: the
//! characters between its begin mark (0x13) and its separator (0x14) are the
//! instruction and are not shown, nor is a field without a separator. A
//! `HYPERLINK` field whose result ends in its paragraph becomes a Markdown
//! link around the result. A footnote or endnote reference character (0x02)
//! becomes a note reference, an inline picture character (0x01) its picture,
//! and a floating-shape anchor (0x08) the pictures it anchors.

use std::collections::HashMap;
use std::io::Read as _;

use litchi_doc::body_text::Story;
use litchi_doc::writer::PictureKind as Kind;

use super::inline::{EmbeddedImage, NoteKey, Piece};
use super::unrepresentable;
use crate::Result;

/// The largest metafile the adapter inflates into a `data:` URI.
const MAX_INFLATED_PICTURE: usize = 64 << 20;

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
}

impl<'d> DocContext<'d> {
    /// Read the fields, notes and story ranges of `document`.
    ///
    /// The field table and the endnotes are read leniently: a document whose
    /// field table cannot be read still hides field instructions, and one
    /// whose endnotes cannot be read keeps their text in the body.
    pub(super) fn new(document: &'d litchi_doc::Document) -> Result<Self> {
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
    /// of another kind, or whose bytes cannot be read, is its placeholder.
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
            Kind::Dib => {
                return match bmp(data) {
                    Some(bytes) => EmbeddedImage::new(alt, title, "image/bmp", &bytes),
                    None => EmbeddedImage::placeholder(alt),
                };
            },
            Kind::Error | Kind::Unknown | Kind::Other(_) => {
                return EmbeddedImage::placeholder(alt);
            },
        };
        if kind.is_meta() && is_zlib(data) {
            let size = file
                .blip()
                .ok()
                .and_then(|blip| blip.meta().map(|meta| meta.header().size));
            if let Some(bytes) = size.and_then(|size| inflate(data, size)) {
                return EmbeddedImage::new(alt, title, mime, &bytes);
            }
        }
        EmbeddedImage::new(alt, title, mime, data)
    }

    /// Project `paragraph` into pieces, each with the index of its run in
    /// the runs returned beside them.
    pub(super) fn project(
        &self,
        paragraph: &litchi_doc::Paragraph,
    ) -> Result<(Vec<litchi_doc::Run>, Vec<(usize, Piece)>)> {
        let runs = paragraph.runs()?;
        let paragraph_end = paragraph.cp_range().map(litchi_doc::CpRange::end);
        let mut pieces = Vec::new();
        let mut stack: Vec<Frame<'_>> = Vec::new();
        let mut link_open = false;
        let mut deferred_notes = Vec::new();
        let hidden = |stack: &[Frame<'_>]| stack.iter().any(|frame| frame.instruction);

        for (index, run) in runs.iter().enumerate() {
            if run.has_mtef_equation() {
                if !hidden(&stack) {
                    pieces.push((index, Piece::Run));
                }
                continue;
            }
            let properties = run.properties();
            if properties.is_spec && properties.symbol.is_some() {
                if !hidden(&stack) {
                    pieces.push((index, Piece::Text(run.displayed_text().into_owned())));
                }
                continue;
            }
            let mut position = run.cp_range().map(litchi_doc::CpRange::start);
            let mut text = String::new();
            let mut inline_pictures = 0usize;
            let flush = |text: &mut String, pieces: &mut Vec<(usize, Piece)>| {
                if !text.is_empty() {
                    pieces.push((index, Piece::Text(std::mem::take(text))));
                }
            };
            for character in run.text()?.chars() {
                let here = position;
                position = position.and_then(|cp| {
                    u32::try_from(character.len_utf16())
                        .ok()
                        .and_then(|width| cp.checked_add(width))
                });
                // A field whose end mark is missing from the text still ends
                // where the field table says: close its link there.
                if link_open
                    && character != '\u{15}'
                    && let Some(cp) = here
                    && stack
                        .iter()
                        .any(|frame| frame.opened && frame.link.is_some_and(|link| cp >= link.end))
                {
                    flush(&mut text, &mut pieces);
                    while let Some(frame) = stack.pop() {
                        if frame.opened
                            && let Some(link) = frame.link
                        {
                            link_open = false;
                            pieces.push((index, link_end(link)));
                            pieces.extend(
                                deferred_notes
                                    .drain(..)
                                    .map(|key| (index, Piece::Note(key))),
                            );
                            break;
                        }
                    }
                }
                match character {
                    '\u{13}' => {
                        flush(&mut text, &mut pieces);
                        let link = here
                            .and_then(|cp| self.links.get(&cp))
                            .filter(|link| paragraph_end.is_some_and(|end| link.end < end));
                        stack.push(Frame {
                            instruction: true,
                            link,
                            opened: false,
                        });
                    },
                    '\u{14}' => {
                        flush(&mut text, &mut pieces);
                        if let Some(frame) = stack.last_mut() {
                            frame.instruction = false;
                        }
                        if !hidden(&stack)
                            && !link_open
                            && let Some(frame) = stack.last_mut()
                            && frame.link.is_some()
                        {
                            frame.opened = true;
                            link_open = true;
                            pieces.push((index, Piece::LinkStart));
                        }
                    },
                    '\u{15}' => {
                        flush(&mut text, &mut pieces);
                        if let Some(frame) = stack.pop()
                            && frame.opened
                            && let Some(link) = frame.link
                        {
                            link_open = false;
                            pieces.push((index, link_end(link)));
                            pieces.extend(
                                deferred_notes
                                    .drain(..)
                                    .map(|key| (index, Piece::Note(key))),
                            );
                        }
                    },
                    _ if hidden(&stack) => {},
                    '\u{1}' if properties.is_spec => {
                        flush(&mut text, &mut pieces);
                        if let Some(image) = run.image() {
                            if inline_pictures > 0 {
                                return Err(unrepresentable(
                                    "Markdown export cannot place several DOC pictures that share one run",
                                ));
                            }
                            inline_pictures += 1;
                            pieces.push((index, Piece::Image(self.image(image))));
                        }
                    },
                    '\u{2}' if properties.is_spec => {
                        flush(&mut text, &mut pieces);
                        if let Some(key) = here.and_then(|cp| self.notes.get(&cp)) {
                            if link_open {
                                deferred_notes.push(*key);
                            } else {
                                pieces.push((index, Piece::Note(*key)));
                            }
                        }
                    },
                    '\u{8}' if properties.is_spec => {
                        flush(&mut text, &mut pieces);
                        let floating = here
                            .and_then(|cp| self.document.floating_images_at(cp).ok())
                            .unwrap_or_default();
                        if floating.is_empty() {
                            if inline_pictures == 0
                                && let Some(image) = run.image()
                            {
                                inline_pictures += 1;
                                pieces.push((index, Piece::Image(self.image(image))));
                            }
                        } else {
                            for image in &floating {
                                pieces.push((index, Piece::Image(self.image(image))));
                            }
                        }
                    },
                    '\0' if properties.is_spec => {},
                    other => text.push(other),
                }
            }
            flush(&mut text, &mut pieces);
        }
        if link_open {
            return Err(super::invariant(
                "a DOC hyperlink that ends in its paragraph was not closed",
            ));
        }
        let last = runs.len().saturating_sub(1);
        pieces.extend(
            deferred_notes
                .into_iter()
                .map(|key| (last, Piece::Note(key))),
        );
        Ok((runs, pieces))
    }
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
fn inflate(data: &[u8], size: u32) -> Option<Vec<u8>> {
    let size = usize::try_from(size).ok()?;
    if size == 0 || size > MAX_INFLATED_PICTURE {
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

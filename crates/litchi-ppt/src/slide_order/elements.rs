//! Element edits of the root transaction: slide comments, shape and text
//! hyperlinks, and table-cell text.
//!
//! Each verb computes complete record replacements from the working
//! artifact's exact records and publishes them through
//! [`Transaction::stage_records`], which keeps every other record byte for
//! byte and carries the change through exact, inverse and durable patches.

mod language;

use std::io::Cursor;

use super::records::Replacement;
use super::{Error, PackageError, Position, Refusal, Result, Transaction};
use crate::comments::{CommentChange, NewComment};

/// Updates to the existing presentation preferences. Omitted atoms keep
/// their exact bytes, including unmodelled flags.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Preferences {
    /// First number used for slide numbering, 0 through 9999.
    pub first_slide_number: Option<u16>,
    /// Presentation reading direction.
    pub right_to_left: Option<bool>,
    /// Complete print settings, inserted if absent.
    pub print: Option<crate::PrintOptions>,
    /// Existing slide show flags.
    pub show: Option<crate::SlideShowFlags>,
}

impl Transaction {
    pub(crate) fn insert_slide_timing(
        &mut self,
        position: Position,
        advance: super::SlideAdvance,
        visual: Option<super::SlideTransitionVisual>,
        hidden: bool,
    ) -> Result<()> {
        use crate::{RecordType, record_wire as wire};
        self.stage_records(Some(position), false, |view| {
            let slide = view.slide.ok_or_else(missing_record)?.bytes;
            let unsupported = || Error::Refused(Refusal::UnsupportedSlideAdvance { position });
            let mut children = wire::children(slide)?;
            let first = children.next().transpose()?.ok_or_else(unsupported)?;
            if wire::record_type(first)? != RecordType::SlideAtom.as_u16()
                || first.len() != 32
                || first[..2] != [2, 0]
            {
                return Err(unsupported());
            }
            for child in children {
                let ty = wire::record_type(child?)?;
                if ty == RecordType::SSSlideInfoAtom.as_u16()
                    || ty == RecordType::SlideAtom.as_u16()
                {
                    return Err(unsupported());
                }
            }
            let mut data = [0u8; 16];
            data[..4].copy_from_slice(&advance.delay_ms().to_le_bytes());
            let flags = u16::from(advance.manual())
                | (u16::from(hidden) << 2)
                | (u16::from(advance.automatic_enabled()) << 10);
            data[10..12].copy_from_slice(&flags.to_le_bytes());
            let [direction, effect, speed] = visual.map_or([0, 0, 1], |v| v.wire);
            data[8] = direction;
            data[9] = effect;
            data[12] = speed;
            let atom = wire::encode(RecordType::SSSlideInfoAtom.as_u16(), 0, 0, &data)?;
            // [MS-PPT] 2.5.1 places the optional timing immediately after SlideAtom.
            let mut body = wire::payload(slide)?.to_vec();
            body.splice(first.len()..first.len(), atom);
            Ok(Replacement {
                slide: Some(wire::rebuild(slide, &body)?),
                document: None,
            })
        })
        .map(drop)
    }

    pub(crate) fn set_preferences(&mut self, change: Preferences) -> Result<()> {
        use crate::consts::RecordType;
        let root = self.working.document.record();
        let missing = |element| {
            Error::Refused(Refusal::UnsupportedElement {
                element,
                reason: "the presentation lacks a unique editable preferences atom",
            })
        };
        let doc = change.first_slide_number.is_some() || change.right_to_left.is_some();
        if doc {
            let current = root
                .children
                .get(
                    self.working
                        .document
                        .structure()
                        .document_atom_child_index(),
                )
                .ok_or_else(|| missing("document"))?;
            crate::DocumentAtom::parse(current)?;
            if change.first_slide_number.is_some_and(|n| n > 9999) {
                return Err(Error::Refused(Refusal::InvalidElementValue {
                    element: "first slide number",
                    reason: "the maximum is 9999",
                }));
            }
        }
        let insert = change.print.is_some() && crate::PrintOptions::parse(root)?.is_none();
        if change.show.is_some() && crate::SlideShowSettings::parse(root)?.is_none() {
            return Err(missing("slide show"));
        }
        self.stage_records(None, true, |view| {
            let original = view.document.ok_or_else(missing_record)?;
            let mut output = original.to_vec();
            let mut insertion = None;
            let mut offset = crate::record_wire::HEADER_LEN;
            for child in crate::record_wire::children(original)? {
                let child = child?;
                let data = &mut output[offset..offset + child.len()];
                let ty = crate::record_wire::record_type(child)?;
                // [MS-PPT] 2.4.1 places print options before the optional
                // custom table styles and the final EndDocumentAtom.
                if insert && matches!(ty, 0x0428 | 0x03ea) && insertion.is_none() {
                    insertion = Some(offset);
                }

                if ty == RecordType::DocumentAtom.as_u16() && doc {
                    if data.len() != 48 {
                        return Err(missing("document"));
                    }
                    if let Some(n) = change.first_slide_number {
                        data[40..42].copy_from_slice(&n.to_le_bytes());
                    }
                    if let Some(rtl) = change.right_to_left {
                        data[46] = u8::from(rtl);
                    }
                } else if ty == RecordType::SlideShowDocInfoAtom.as_u16()
                    && let Some(flags) = change.show
                {
                    let bits = data.get_mut(84..86).ok_or_else(|| missing("slide show"))?;
                    let old = u16::from_le_bytes([bits[0], bits[1]]);
                    bits.copy_from_slice(&flags.merge(old)?.to_le_bytes());
                } else if ty == RecordType::PrintOptionsAtom.as_u16()
                    && let Some(print) = change.print
                {
                    if data.len() != 13 {
                        return Err(missing("print"));
                    }
                    data.copy_from_slice(&print.to_record_bytes());
                }
                offset += child.len();
            }
            if insert && let Some(print) = change.print {
                let at = insertion.ok_or_else(|| missing("print"))?;
                output.splice(at..at, print.to_record_bytes());
                output = crate::record_wire::rebuild(
                    original,
                    &output[crate::record_wire::HEADER_LEN..],
                )?;
            }
            Ok(Replacement {
                document: (output != original).then_some(output),
                slide: None,
            })
        })
        .map(drop)
    }

    /// The working artifact's presentation projection: the opened source
    /// while nothing is staged, else a parse of the working bytes.
    pub(super) fn working_presentation(&self) -> Result<crate::Presentation> {
        if let Some(opened) = self.opened_source() {
            return Ok(opened.clone());
        }
        let mut reader = crate::raw::Reader::from_reader_with_options(
            Cursor::new(self.working.bytes()),
            self.working.open_options(),
        )?;
        Ok(reader.presentation_with_options(self.working.open_options())?)
    }

    /// Replace page dimensions in the live DocumentAtom ([MS-PPT] 2.4.2).
    pub(crate) fn set_page_dimensions(
        &mut self,
        size: crate::DocumentDimensions,
        preset: Option<crate::SlideSizeType>,
        notes: Option<crate::DocumentDimensions>,
    ) -> Result<()> {
        for (element, page) in [
            ("slide dimensions", Some(size)),
            ("notes dimensions", notes),
        ] {
            let Some(page) = page else { continue };
            crate::DocumentDimensions::new(page.width, page.height).map_err(|_| {
                Error::Refused(Refusal::InvalidElementValue {
                    element,
                    reason: "each side must be between 576 and 32256 master units",
                })
            })?;
        }
        let source = &self.working.document;
        let current = crate::DocumentDimensions::from_document(source.record()).ok_or(
            Error::Refused(Refusal::UnsupportedElement {
                element: "slide dimensions",
                reason: "the document has no unique valid slide-size owner",
            }),
        )?;
        let preset = preset.or((current != size).then_some(crate::SlideSizeType::Custom));
        if preset.is_none() && notes.is_none() {
            return Ok(());
        }
        let index = source.structure().document_atom_child_index();
        self.stage_records(None, true, |view| {
            let document = view.document.ok_or_else(missing_record)?;
            let mut offset = crate::record_wire::HEADER_LEN;
            for child in crate::record_wire::children(document)?.take(index) {
                offset += child?.len();
            }
            let mut output = document.to_vec();
            let data = output
                .get_mut(offset + 8..offset + 48)
                .ok_or_else(missing_record)?;
            data[..4].copy_from_slice(&size.width.to_le_bytes());
            data[4..8].copy_from_slice(&size.height.to_le_bytes());
            if let Some(notes) = notes {
                data[8..12].copy_from_slice(&notes.width.to_le_bytes());
                data[12..16].copy_from_slice(&notes.height.to_le_bytes());
            }
            if let Some(preset) = preset {
                data[34..36].copy_from_slice(&preset.as_u16().to_le_bytes());
            }
            Ok(Replacement {
                document: (output != document).then_some(output),
                slide: None,
            })
        })
        .map(drop)
    }

    /// Set the requested mirror flags in the selected shape's OfficeArtFSP.
    pub(crate) fn set_shape_flip(
        &mut self,
        target: crate::text_edit::Target,
        horizontal: Option<bool>,
        vertical: Option<bool>,
    ) -> Result<()> {
        let position = target.slide();
        self.require_position(position)?;
        let persist_id = self.document.slides()?[position.get()].persist_id();
        let source_position = self
            .working
            .document
            .slides()
            .iter()
            .position(|slide| slide.persist_id() == persist_id)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let presentation = self.working_presentation()?;
        let slide = presentation
            .slide_at(source_position)?
            .ok_or(Error::Refused(Refusal::SlideNotFound { position }))?;
        let shape = slide
            .shapes()?
            .get(target.shape().get())
            .ok_or(Error::Refused(Refusal::ElementNotFound {
                element: "shape",
            }))?;
        let placeholder = matches!(shape, crate::shapes::ShapeEnum::Placeholder(_));
        let supports_flip = match shape {
            crate::shapes::ShapeEnum::Picture(picture) => {
                picture.frame_kind() == crate::shapes::PictureFrameKind::Picture
            },
            crate::shapes::ShapeEnum::AutoShape(_)
            | crate::shapes::ShapeEnum::Group(_)
            | crate::shapes::ShapeEnum::Line(_)
            | crate::shapes::ShapeEnum::TextBox(_)
            | crate::shapes::ShapeEnum::Placeholder(_) => true,
            _ => false,
        };
        let shape_id = crate::text_edit::native_shape_id(shape);
        let attached = slide.is_attached_connector(shape_id)?;
        self.stage_records(Some(position), false, |view| {
            let original = view.slide.ok_or_else(missing_record)?.bytes;
            let updated =
                crate::hyperlink::edit::rewrite_slide_shape(original, shape_id, &mut |shape| {
                    set_fsp_flip(shape, horizontal, vertical, placeholder)
                })?;
            if attached && updated != original {
                return Err(Error::Refused(Refusal::UnsupportedElement {
                    element: "connector",
                    reason: "a solver rule controls the connector endpoints",
                }));
            }
            if !supports_flip && updated != original {
                return Err(Error::Refused(Refusal::UnsupportedElement {
                    element: "shape",
                    reason: "this frame does not support mirror edits",
                }));
            }
            Ok(Replacement {
                slide: (updated != original).then_some(updated),
                document: None,
            })
        })
        .map(drop)
    }

    /// The next per-author comment index: one more than the author's highest
    /// index on any slide and than the author's document-level seed.
    fn next_comment_index(&self, author: &str) -> Result<i32> {
        let presentation = self.working_presentation()?;
        let mut highest = 0_i32;
        for slide in presentation.comments()? {
            for comment in slide.comments {
                if comment.author == author {
                    highest = highest.max(comment.index);
                }
            }
        }
        let authors = crate::comments::Authors::parse(
            presentation.live_document_record()?.as_ref(),
            &presentation.source_limits(),
        )?;
        if let Some(seed) = authors
            .find(author)
            .and_then(|entry| entry.comment_index_seed)
        {
            highest = highest.max(seed);
        }
        highest
            .checked_add(1)
            .ok_or(Error::Refused(Refusal::InvalidElementValue {
                element: "comment",
                reason: "the author's comment index is exhausted",
            }))
    }

    /// Append a comment to the slide at a projected position; returns its
    /// zero-based position among the slide's comments.
    ///
    /// The comment goes after the slide's existing `Comment10Container`
    /// records in its `___PPT10` programmable tag, which is created when
    /// absent. Its index is the author's next one; a document-level author
    /// entry has its seed raised to it. The author list is not extended.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an absent or inserted slide, a value the
    /// records cannot hold, a slide whose tags are ambiguous, or a changed
    /// signed source.
    pub(crate) fn add_comment(
        &mut self,
        position: Position,
        comment: &NewComment,
    ) -> Result<usize> {
        let index = self.next_comment_index(&comment.author)?;
        let mut added = 0;
        self.stage_records(Some(position), true, |view| {
            let slide = view.slide.ok_or_else(missing_record)?;
            let (record, at) = crate::comments::edit::add(slide.bytes, comment, index)?;
            added = at;
            let document = match view.document {
                Some(document) => {
                    crate::comments::edit::raise_author_seed(document, &comment.author, index)?
                },
                None => None,
            };
            Ok(Replacement {
                slide: Some(record),
                document,
            })
        })?;
        Ok(added)
    }

    /// Change the text or anchor of the comment at `comment` on the slide at
    /// a projected position. An unchanged value is an exact no-op.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an absent slide or comment, a value the
    /// records cannot hold, or a changed signed source.
    pub(crate) fn set_comment(
        &mut self,
        position: Position,
        comment: Position,
        change: &CommentChange,
    ) -> Result<()> {
        self.stage_records(Some(position), false, |view| {
            let slide = view.slide.ok_or_else(missing_record)?;
            Ok(Replacement {
                slide: crate::comments::edit::set(slide.bytes, comment.get(), change)?,
                document: None,
            })
        })
        .map(drop)
    }

    /// Remove the comment at `comment` from the slide at a projected
    /// position. The slide's programmable tag stays, possibly empty.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an absent slide or comment, or a changed
    /// signed source.
    pub(crate) fn remove_comment(&mut self, position: Position, comment: Position) -> Result<()> {
        self.stage_records(Some(position), false, |view| {
            let slide = view.slide.ok_or_else(missing_record)?;
            Ok(Replacement {
                slide: Some(crate::comments::edit::remove(slide.bytes, comment.get())?),
                document: None,
            })
        })
        .map(drop)
    }
}

/// Patch only fFlipH and fFlipV in the single OfficeArtFSP ([MS-ODRAW] 2.2.40).
fn set_fsp_flip(
    shape: &[u8],
    horizontal: Option<bool>,
    vertical: Option<bool>,
    placeholder: bool,
) -> Result<Vec<u8>> {
    use crate::odraw::{Flags, RecordKind};
    use crate::record_wire as wire;

    let mut offset = wire::HEADER_LEN;
    let mut start = None;
    for child in wire::children(shape)? {
        let child = child?;
        if wire::record_type(child)? == RecordKind::Sp.raw() {
            if wire::record_version(child)? != 2 || child.len() != 16 || start.is_some() {
                return Err(PackageError::Corrupted(
                    "PPT shape has an invalid or duplicate OfficeArtFSP".into(),
                )
                .into());
            }
            start = Some(offset + 12);
        }
        offset += child.len();
    }
    let start = start
        .ok_or_else(|| PackageError::Corrupted("PPT shape is missing its OfficeArtFSP".into()))?;
    let mut output = shape.to_vec();
    let field: &mut [u8; 4] = (&mut output[start..start + 4])
        .try_into()
        .map_err(|_| missing_record())?;
    let mut flags = Flags::from_bits_retain(u32::from_le_bytes(*field));
    if let Some(value) = horizontal {
        if placeholder && value != flags.contains(Flags::FLIP_H) {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "placeholder",
                reason: "a horizontal mirror of a text placeholder is lost on import",
            }));
        }
        flags.set(Flags::FLIP_H, value);
    }
    if let Some(value) = vertical {
        flags.set(Flags::FLIP_V, value);
    }
    *field = flags.bits().to_le_bytes();
    wire::finish_drawing_edit(shape, &mut output, 0)?;
    Ok(output)
}

fn missing_record() -> Error {
    PackageError::Corrupted("PPT element edit lost its selected record".into()).into()
}

impl Transaction {
    /// The `OfficeArt` shape ID of the cell at `row`, `column` of the table
    /// at `target` in the working artifact.
    pub(super) fn table_cell_shape_id(
        &self,
        target: crate::text_edit::Target,
        row: Position,
        column: Position,
    ) -> Result<u32> {
        let refusal = |element| Error::Refused(Refusal::ElementNotFound { element });
        let presentation = self.working_presentation()?;
        let projected = self.document.slides()?;
        let persist_id = projected
            .get(target.slide().get())
            .ok_or(Error::Refused(Refusal::SlideNotFound {
                position: target.slide(),
            }))?
            .persist_id();
        let slide = presentation
            .slides()?
            .into_iter()
            .find(|slide| slide.persist_id() == persist_id)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let shapes = slide.shapes()?;
        let table = shapes
            .get(target.shape().get())
            .and_then(crate::shapes::ShapeEnum::as_table)
            .ok_or_else(|| refusal("table"))?;
        if row.get() >= table.rows() {
            return Err(refusal("table row"));
        }
        if column.get() >= table.columns() {
            return Err(refusal("table column"));
        }
        table
            .cell_shape_id(row.get(), column.get())
            .ok_or(Error::Refused(Refusal::UnsupportedElement {
                element: "table cell",
                reason: "the cell is covered by a merged cell",
            }))
    }

    /// Replace the text of one table cell.
    ///
    /// A legacy table is a group of cell shapes; the cell's shape text is
    /// rewritten under the ordinary shape-text closure rules: formatting
    /// runs follow the minimal edit of the text, and a changed length refuses
    /// where it would cut a field, bookmark or interaction range. Equal text
    /// is an exact no-op.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an absent slide, table, row or column, a
    /// merged-away cell, a cell without editable text, an unrepresentable
    /// text, or a changed signed source.
    pub(crate) fn set_table_cell_text(
        &mut self,
        target: crate::text_edit::Target,
        row: Position,
        column: Position,
        text: &str,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        let shape_id = self.table_cell_shape_id(target, row, column)?;
        let mut repairs = crate::ToleranceReport::default();
        let persist_id = self.document.slides()?[target.slide().get()].persist_id();
        self.stage_records(Some(target.slide()), false, |view| {
            let slide = view.slide.ok_or_else(missing_record)?;
            Ok(Replacement {
                slide: crate::text_edit::rewrite_shape_text_by_id(
                    slide.bytes,
                    shape_id,
                    text,
                    &mut repairs,
                )?,
                document: None,
            })
        })?;
        repairs.locate_from(
            0,
            crate::leniency::DefectLocation {
                persist_id: Some(persist_id),
                shape_id: Some(shape_id),
            },
        );
        self.edit_report.append(&repairs);
        Ok(())
    }
}

impl Transaction {
    /// The working artifact's slide at a projected position, its shape at a
    /// source-order index, the shape's `OfficeArt` ID, and the shape's
    /// current click hyperlink.
    fn shape_click(
        &self,
        target: crate::text_edit::Target,
    ) -> Result<(u32, Option<crate::hyperlink::Click>)> {
        let presentation = self.working_presentation()?;
        let projected = self.document.slides()?;
        let persist_id = projected
            .get(target.slide().get())
            .ok_or(Error::Refused(Refusal::SlideNotFound {
                position: target.slide(),
            }))?
            .persist_id();
        let slide_ids = projected
            .iter()
            .map(|slide| slide.slide_id())
            .collect::<Vec<_>>();
        let slide = presentation
            .slides()?
            .into_iter()
            .find(|slide| slide.persist_id() == persist_id)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let shapes = slide.shapes()?;
        let shape =
            shapes
                .get(target.shape().get())
                .ok_or(Error::Refused(Refusal::ElementNotFound {
                    element: "shape",
                }))?;
        if matches!(shape, crate::shapes::ShapeEnum::Group(_)) {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "group",
                reason: "group hyperlinks lose their destinations on import",
            }));
        }
        let shape_id = crate::text_edit::native_shape_id(shape);
        let hyperlinks = presentation.hyperlinks()?;
        let current = slide
            .shape_interactions()?
            .into_iter()
            .find(|entry| entry.shape_id == shape_id)
            .and_then(|entry| {
                entry.interactions.iter().find_map(|interaction| {
                    crate::hyperlink::Click::resolve(interaction, &hyperlinks, &slide_ids)
                })
            });
        Ok((shape_id, current))
    }

    /// Set (`Some`) or remove (`None`) the click hyperlink of the top-level
    /// shape at `target`.
    ///
    /// A URL or slide link appends an `ExHyperlinkContainer` to the live
    /// document's external-object list (raising its identifier seed) and,
    /// with a tooltip, an `ExHyperlink9Container` screen tip to its
    /// `___PPT9` tag; a jump needs no definition. Definitions a replaced or
    /// removed link leaves unused are kept, as `PowerPoint` keeps them. An
    /// equal link is an exact no-op.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an absent slide or shape, a slide target
    /// outside the presentation, an empty URL, ambiguous client data, or a
    /// changed signed source.
    pub(crate) fn set_shape_hyperlink(
        &mut self,
        target: crate::text_edit::Target,
        click: Option<&crate::hyperlink::Click>,
    ) -> Result<()> {
        use crate::hyperlink::Target as LinkTarget;
        use crate::hyperlink::edit::{
            Definition, add_definition, click_atom, click_container, set_shape_click,
        };

        self.require_position(target.slide())?;
        let (shape_id, current) = self.shape_click(target)?;
        if current.as_ref() == click {
            return Ok(());
        }
        let invalid = |reason| {
            Error::Refused(Refusal::InvalidElementValue {
                element: "hyperlink",
                reason,
            })
        };
        let slide_location = match click.map(|click| &click.target) {
            Some(LinkTarget::Url(url)) if url.is_empty() || url.contains('\0') => {
                return Err(invalid("the URL is empty or holds a NUL character"));
            },
            Some(LinkTarget::Slide(position)) => {
                let slide_id = self
                    .document
                    .slides()?
                    .get(position.get())
                    .ok_or(invalid("the target slide is outside the presentation"))?
                    .slide_id();
                let number = position.get() + 1;
                Some((
                    format!("Slide {number}"),
                    format!("{slide_id},{number},Slide {number}"),
                ))
            },
            Some(LinkTarget::Jump(
                crate::hyperlink::InteractionJump::None
                | crate::hyperlink::InteractionJump::LastSlideViewed,
            )) => return Err(invalid("the jump is not a hyperlink target")),
            _ => None,
        };
        let needs_definition = matches!(
            click.map(|click| &click.target),
            Some(LinkTarget::Url(_) | LinkTarget::Slide(_))
        );
        if click.is_some_and(|click| click.tooltip.is_some()) && !needs_definition {
            return Err(invalid("a slide-show jump has no screen tip"));
        }
        let source_limits = self.source.limits();
        self.stage_records(Some(target.slide()), needs_definition, |view| {
            let slide = view.slide.ok_or_else(missing_record)?;
            let Some(click) = click else {
                return Ok(Replacement {
                    slide: set_shape_click(slide.bytes, shape_id, None, &source_limits)?,
                    document: None,
                });
            };
            let (document, id) = match (&click.target, view.document) {
                (LinkTarget::Url(url), Some(document)) => {
                    let (record, id) = add_definition(
                        document,
                        &Definition {
                            friendly_name: url,
                            target: Some(url),
                            location: None,
                            tooltip: click.tooltip.as_deref(),
                        },
                        &source_limits,
                    )?;
                    (Some(record), id)
                },
                (LinkTarget::Slide(_), Some(document)) => {
                    let (friendly, location) =
                        slide_location.as_ref().ok_or_else(missing_record)?;
                    let (record, id) = add_definition(
                        document,
                        &Definition {
                            friendly_name: friendly,
                            target: None,
                            location: Some(location),
                            tooltip: click.tooltip.as_deref(),
                        },
                        &source_limits,
                    )?;
                    (Some(record), id)
                },
                _ => (None, 0),
            };
            let container = click_container(&click_atom(&click.target, id), &source_limits)?;
            Ok(Replacement {
                slide: set_shape_click(slide.bytes, shape_id, Some(&container), &source_limits)?,
                document,
            })
        })?;
        if self.shape_click(target)?.1.as_ref() != click {
            return Err(PackageError::Corrupted(
                "published PPT shape hyperlink did not read back".into(),
            )
            .into());
        }
        Ok(())
    }
}

impl Transaction {
    /// The persist ID and the `OfficeArt` shape ID of the top-level shape at
    /// `target`, and the shape's text runs in the working artifact.
    fn shape_runs(
        &self,
        target: crate::text_edit::Target,
    ) -> Result<(
        u32,
        u32,
        Option<crate::text_edit::TextRuns>,
        crate::Presentation,
    )> {
        let presentation = self.working_presentation()?;
        let persist_id = self
            .document
            .slides()?
            .get(target.slide().get())
            .ok_or(Error::Refused(Refusal::SlideNotFound {
                position: target.slide(),
            }))?
            .persist_id();
        let slide = presentation
            .slides()?
            .into_iter()
            .find(|slide| slide.persist_id() == persist_id)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let shapes = slide.shapes()?;
        let shape_id = shapes
            .get(target.shape().get())
            .map(crate::text_edit::native_shape_id)
            .ok_or(Error::Refused(Refusal::ElementNotFound {
                element: "shape",
            }))?;
        let runs = slide.shape_text_runs(shape_id)?;
        drop(slide);
        Ok((persist_id, shape_id, runs, presentation))
    }

    pub(crate) fn replace_run(
        &mut self,
        target: crate::text_edit::Target,
        range: std::ops::Range<usize>,
        text: &str,
        style: &crate::text_edit::TextStyle,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        if text.contains(['\r', '\n', '\u{b}'])
            || (text.is_empty() && *style != Default::default())
            || style.paragraph != Default::default()
        {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "run",
                reason: "run formatting requires a nonempty span within a single line",
            }));
        }
        let (persist_id, id, _, _) = self.shape_runs(target)?;
        let limits = crate::text_edit::runs::interaction_limits_for_source(self.source.limits());
        self.stage_records(Some(target.slide()), true, |view| {
            let (slide, document) = crate::text_edit::runs::rewrite(
                view.slide.ok_or_else(missing_record)?.bytes,
                view.document.ok_or_else(missing_record)?,
                persist_id,
                id,
                &|records| {
                    crate::text_edit::runs::replace_run(records, range.clone(), text, limits)
                },
            )?;
            Ok(Replacement { slide, document })
        })?;
        if *style != Default::default() {
            let end = range
                .start
                .checked_add(text.encode_utf16().count())
                .ok_or_else(missing_record)?;
            self.set_text_style(target, None, range.start..end, style)?;
        }
        Ok(())
    }

    pub(crate) fn set_text_indentation(
        &mut self,
        target: crate::text_edit::Target,
        paragraph: Option<Position>,
        margin: Option<i16>,
        indent: Option<i16>,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        if margin.is_some_and(|m| m < 0) {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "paragraph",
                reason: "the left margin must be nonnegative",
            }));
        }
        let (persist, id, body, presentation) = self.shape_runs(target)?;
        let body = body.ok_or(Error::Refused(Refusal::UnsupportedElement {
            element: "paragraph",
            reason: "a ruler requires a local text body",
        }))?;
        let slide = presentation
            .slides()?
            .into_iter()
            .find(|s| s.persist_id() == persist)
            .ok_or_else(missing_record)?;
        let index = paragraph.map(Position::get);
        let (old, delta) = body.indentation(&presentation, &slide, index);
        if margin.is_none_or(|m| Some(m) == old)
            && indent.is_none_or(|d| Some(i32::from(d)) == delta)
        {
            return Ok(());
        }
        if body.text().is_empty() {
            return Err(Error::Refused(Refusal::UnsupportedElement {
                element: "paragraph",
                reason: "a ruler on an empty text body is lost on import",
            }));
        }
        let defaults = super::effective::Defaults::for_slide(&presentation, &slide);
        self.stage_records(Some(target.slide()), false, |view| {
            let bytes = view.slide.ok_or_else(missing_record)?.bytes;
            let slide = crate::text_edit::runs::rewrite_ruler(
                bytes, id, &body, &defaults, index, margin, indent,
            )?;
            Ok(Replacement {
                slide,
                document: None,
            })
        })
        .map(drop)
    }

    pub(crate) fn set_text_style(
        &mut self,
        target: crate::text_edit::Target,
        cell: Option<(Position, Position)>,
        range: std::ops::Range<usize>,
        style: &crate::text_edit::TextStyle,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        let invalid = |reason| {
            Error::Refused(Refusal::InvalidElementValue {
                element: "text format",
                reason,
            })
        };
        let pf = &style.paragraph;
        if pf.level.is_some_and(|v| v > 4)
            || [pf.line, pf.before, pf.after]
                .into_iter()
                .flatten()
                .any(|v| v > 13200)
            || pf
                .bullet
                .flatten()
                .is_some_and(|c| c.len_utf16() != 1 || c.is_control())
            || style.baseline.is_some_and(|v| !(-100..=100).contains(&v))
            || style
                .character
                .size
                .is_some_and(|v| !(1..=4000).contains(&v))
        {
            return Err(invalid("the requested format exceeds the native range"));
        }
        let persist_id = self.document.slides()?[target.slide().get()].persist_id();
        let presentation = self.working_presentation()?;
        if style.font.is_some() || style.east_asian_font.is_some() {
            let fonts = presentation.base_fonts()?;
            for index in [style.font, style.east_asian_font].into_iter().flatten() {
                if fonts.as_ref().and_then(|base| base.get(index)).is_none() {
                    return Err(invalid(
                        "the requested font is absent from this presentation",
                    ));
                }
            }
        }
        let index = self
            .working
            .document
            .slides()
            .iter()
            .position(|s| s.persist_id() == persist_id)
            .ok_or(Error::Refused(Refusal::UncommittedSlideDependency))?;
        let slide = presentation.slide_at(index)?.ok_or_else(missing_record)?;
        let defaults = super::effective::Defaults::for_slide(&presentation, &slide);
        let id = if let Some((row, column)) = cell {
            self.table_cell_shape_id(target, row, column)?
        } else {
            let shape = slide
                .shapes()?
                .get(target.shape().get())
                .ok_or_else(missing_record)?;
            if pf.bullet.is_some()
                && shape
                    .as_textbox()
                    .and_then(|s| s.text_style_extension9())
                    .is_some()
            {
                return Err(Error::Refused(Refusal::UnsupportedElement {
                    element: "paragraph",
                    reason: "extended bullet definitions require a separate style edit",
                }));
            }
            crate::text_edit::native_shape_id(shape)
        };
        let limits = crate::text_edit::runs::interaction_limits_for_source(self.source.limits());
        self.stage_records(Some(target.slide()), true, |view| {
            let (slide, document) = crate::text_edit::runs::rewrite(
                view.slide.ok_or_else(missing_record)?.bytes,
                view.document.ok_or_else(missing_record)?,
                persist_id,
                id,
                &|records| {
                    crate::text_edit::runs::style_body(
                        records,
                        range.clone(),
                        style,
                        limits,
                        &defaults,
                    )
                },
            )?;
            Ok(Replacement { slide, document })
        })
        .map(drop)
    }

    /// Apply character formatting to the UTF-16 units `start..start +
    /// length` of the text of the top-level shape at `target`.
    ///
    /// The body's `StyleTextPropAtom` runs are split at the range ends and
    /// the format applied to the runs inside; a body without a style atom
    /// gains one. An outline-backed placeholder's slide-list body is edited
    /// in the live document. A range that already shows the format is an
    /// exact no-op.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an absent slide or shape, a shape without
    /// editable text, a range outside its text, an unrepresentable size, a
    /// style atom the run model does not reproduce byte for byte, or a
    /// changed signed source.
    pub(crate) fn set_run_format(
        &mut self,
        target: crate::text_edit::Target,
        start: usize,
        length: usize,
        format: &crate::text_edit::RunFormat,
    ) -> Result<()> {
        self.require_position(target.slide())?;
        if format.size.is_some_and(|size| !(1..=4000).contains(&size)) {
            return Err(Error::Refused(Refusal::InvalidElementValue {
                element: "run",
                reason: "a font size is 1 to 4000 points",
            }));
        }
        let (_, _, runs, _) = self.shape_runs(target)?;
        let runs = runs.ok_or(Error::Refused(Refusal::ElementNotFound { element: "run" }))?;
        let end = start
            .checked_add(length)
            .filter(|end| length > 0 && *end <= runs.text().encode_utf16().count() + 1)
            .ok_or(Error::Refused(Refusal::InvalidElementValue {
                element: "run",
                reason: "the range is outside the shape's text",
            }))?;
        self.set_text_style(
            target,
            None,
            start..end,
            &crate::text_edit::TextStyle {
                character: *format,
                ..Default::default()
            },
        )
    }

    /// Set (`Some`) or remove (`None`) the click hyperlink over exactly the
    /// UTF-16 units `start..start + length` of the text of the top-level
    /// shape at `target`, as an `InteractiveInfo` and `TextInteractiveInfoAtom`
    /// pair; definitions follow [`Self::set_shape_hyperlink`]. An equal link is
    /// an exact no-op.
    ///
    /// # Errors
    ///
    /// Returns a typed refusal for an absent slide or shape, a range outside
    /// the text or overlapping another link, an invalid target, or a changed
    /// signed source.
    pub(crate) fn set_text_hyperlink(
        &mut self,
        target: crate::text_edit::Target,
        start: usize,
        length: usize,
        click: Option<&crate::hyperlink::Click>,
    ) -> Result<()> {
        use crate::hyperlink::Target as LinkTarget;
        use crate::hyperlink::edit::{Definition, add_definition, click_atom, click_container};

        self.require_position(target.slide())?;
        let (persist_id, shape_id, runs, presentation) = self.shape_runs(target)?;
        let runs = runs.ok_or(Error::Refused(Refusal::ElementNotFound { element: "run" }))?;
        let end = start
            .checked_add(length)
            .filter(|end| length > 0 && *end <= runs.text().encode_utf16().count() + 1)
            .ok_or(Error::Refused(Refusal::InvalidElementValue {
                element: "hyperlink",
                reason: "the range is outside the shape's text",
            }))?;
        let current = runs
            .links()
            .iter()
            .filter(|link| link.start == start && link.end == end)
            .find_map(|link| presentation.resolve_click(&link.interaction).transpose())
            .transpose()?;
        if current.as_ref() == click {
            return Ok(());
        }
        let invalid = |reason| {
            Error::Refused(Refusal::InvalidElementValue {
                element: "hyperlink",
                reason,
            })
        };
        let slide_location = match click.map(|click| &click.target) {
            Some(LinkTarget::Url(url)) if url.is_empty() || url.contains('\0') => {
                return Err(invalid("the URL is empty or holds a NUL character"));
            },
            Some(LinkTarget::Slide(position)) => {
                let slide_id = self
                    .document
                    .slides()?
                    .get(position.get())
                    .ok_or(invalid("the target slide is outside the presentation"))?
                    .slide_id();
                let number = position.get() + 1;
                Some((
                    format!("Slide {number}"),
                    format!("{slide_id},{number},Slide {number}"),
                ))
            },
            Some(LinkTarget::Jump(
                crate::hyperlink::InteractionJump::None
                | crate::hyperlink::InteractionJump::LastSlideViewed,
            )) => return Err(invalid("the jump is not a hyperlink target")),
            _ => None,
        };
        if click.is_some_and(|click| {
            click.tooltip.is_some()
                && !matches!(click.target, LinkTarget::Url(_) | LinkTarget::Slide(_))
        }) {
            return Err(invalid("a slide-show jump has no screen tip"));
        }
        let source_limits = self.source.limits();
        self.stage_records(Some(target.slide()), true, |view| {
            let slide = view.slide.ok_or_else(missing_record)?;
            let mut document = view.document.ok_or_else(missing_record)?.to_vec();
            let mut document_changed = false;
            let container = match click {
                None => None,
                Some(click) => {
                    let definition = match &click.target {
                        LinkTarget::Url(url) => Some(Definition {
                            friendly_name: url,
                            target: Some(url),
                            location: None,
                            tooltip: click.tooltip.as_deref(),
                        }),
                        LinkTarget::Slide(_) => {
                            let (friendly, location) =
                                slide_location.as_ref().ok_or_else(missing_record)?;
                            Some(Definition {
                                friendly_name: friendly,
                                target: None,
                                location: Some(location),
                                tooltip: click.tooltip.as_deref(),
                            })
                        },
                        LinkTarget::Jump(_) => None,
                    };
                    let id = match definition {
                        Some(definition) => {
                            let (record, id) =
                                add_definition(&document, &definition, &source_limits)?;
                            document = record;
                            document_changed = true;
                            id
                        },
                        None => 0,
                    };
                    Some(click_container(
                        &click_atom(&click.target, id),
                        &source_limits,
                    )?)
                },
            };
            let (slide, outline) = crate::text_edit::runs::rewrite(
                slide.bytes,
                &document,
                persist_id,
                shape_id,
                &|records| {
                    crate::text_edit::runs::link_body(
                        records,
                        start,
                        end,
                        container.as_deref(),
                        &source_limits,
                    )
                },
            )?;
            let document = match outline {
                Some(outline) => Some(outline),
                None => document_changed.then_some(document),
            };
            Ok(Replacement { slide, document })
        })?;
        let (_, _, runs, presentation) = self.shape_runs(target)?;
        let published = runs
            .ok_or_else(missing_record)?
            .links()
            .iter()
            .filter(|link| link.start == start && link.end == end)
            .find_map(|link| presentation.resolve_click(&link.interaction).transpose())
            .transpose()?;
        if published.as_ref() != click {
            return Err(PackageError::Corrupted(
                "published PPT text hyperlink did not read back".into(),
            )
            .into());
        }
        Ok(())
    }
}

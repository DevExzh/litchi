//! Slide content, color schemes and master fills.
use super::{Edit, NewSlide, Position, Result};
use crate::external_media::{Settings, Source};

/// The image of a new embedded picture frame.
#[derive(Debug)]
pub enum PictureSource {
    /// A complete PNG, JPEG, BMP, TIFF, EMF or WMF file.
    File(Vec<u8>),
    /// A picture already embedded in the same presentation.
    Stored(crate::writer::PictureId),
}

impl Edit {
    /// Copy a slide with optional changes to its layout, title and first body.
    /// Omitted values come from the source slide.
    ///
    /// # Errors
    ///
    /// Refuses unsupported dependencies, ambiguous text owners and incompatible layouts.
    pub fn duplicate_slide_with(
        &mut self,
        from: Position,
        destination: Position,
        layout: Option<crate::writer::spec::SlideLayoutType>,
        title: Option<&str>,
        body: Option<&str>,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.duplicate_slide_with(from, destination, layout, title, body)
        })
    }

    /// Edit one character run in a table cell. Member, row and column
    /// positions start at zero. An empty member path selects a direct table.
    ///
    /// # Errors
    ///
    /// Refuses covered cells, invalid text ranges and incompatible alternate drawings.
    pub fn set_table_run(
        &mut self,
        root: super::Target,
        members: &[usize],
        cell: (Position, Position),
        change: &crate::slide_order::TableRun,
    ) -> Result<()> {
        self.stage(1, |tx| tx.set_table_run(root, members, cell, change))
    }

    /// Change a table on a slide or in a group. Each member index selects a child,
    /// starting at zero. For insertions, supply an optional size in master
    /// units and one seed per column (one shared seed for a new column).
    ///
    /// # Errors
    ///
    /// Refuses ambiguous paths, unsafe layouts or seeds covered by a merge.
    pub fn change_table_at(
        &mut self,
        group: super::Target,
        members: &[usize],
        change: crate::slide_order::TableChange,
        size: Option<i32>,
        texts: &[&str],
    ) -> Result<()> {
        use crate::slide_order::TableChange::*;
        let insert = matches!(change, InsertRow(_) | InsertColumn(_));
        if (!insert && (size.is_some() || !texts.is_empty()))
            || (matches!(change, InsertColumn(_)) && texts.len() > 1)
        {
            return Err(crate::slide_order::Error::Refused(crate::slide_order::Refusal::InvalidElementValue {
                element: "table", reason: "supply size or seed text only for an insertion, with a single seed for a column",
            }).into());
        }
        self.stage(1, |tx| {
            tx.change_table_at(group, members, change, size, insert.then_some(texts))
        })
    }

    /// Change the drawing properties and sibling position of a group member.
    /// Each index in `members` selects a child of the previous group, starting
    /// at `group`. Positions count from zero at the back.
    ///
    /// # Errors
    ///
    /// Refuses missing members, ambiguous records and invalid positions.
    pub fn set_group_member(
        &mut self,
        group: super::Target,
        members: &[usize],
        changes: &[crate::slide_order::DrawingChange],
        order: Option<Position>,
    ) -> Result<()> {
        self.change_group_member(group, members, [None; 4], [None; 2], changes, order)
    }

    /// Set a member's slide coordinates in EMUs (left, top, width and height),
    /// mirror flags, drawing properties and position among its siblings.
    /// Each index in `members` counts from zero inside the previous group.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous member paths, degenerate group spaces and invalid frames.
    pub fn change_group_member(
        &mut self,
        group: super::Target,
        members: &[usize],
        geometry: [Option<i64>; 4],
        flips: [Option<bool>; 2],
        changes: &[crate::slide_order::DrawingChange],
        order: Option<Position>,
    ) -> Result<()> {
        if members.is_empty() {
            return Err(crate::slide_order::Error::Refused(
                crate::slide_order::Refusal::ElementNotFound {
                    element: "group member",
                },
            )
            .into());
        }
        self.stage(
            usize::from(!changes.is_empty() || geometry != [None; 4])
                + usize::from(order.is_some())
                + usize::from(flips != [None; 2]),
            |inner| {
                inner.member_frame(group, members, geometry, changes)?;
                if flips != [None; 2] {
                    inner.set_shape_flip(group, members, flips[0], flips[1])?;
                }
                if let Some(to) = order {
                    inner.set_shape_order(group, members, to)?;
                }
                Ok(())
            },
        )
    }

    /// Append a picture to a slide, reusing an identical stored image.
    ///
    /// # Errors
    ///
    /// Refuses missing or malformed images, invalid anchors and drawings
    /// without room for another shape.
    pub fn append_picture(
        &mut self,
        slide: Position,
        anchor: crate::Anchor,
        source: PictureSource,
    ) -> Result<super::Target> {
        self.stage(1, |tx| tx.append_picture(slide, anchor, source))
    }

    /// Append a rectangular table to a slide. Coordinates, column widths and
    /// row heights are in master units (1/576 inch). Supply one string per
    /// cell in row-major order, with CR between paragraphs.
    ///
    /// # Errors
    ///
    /// Refuses invalid grids, coordinates outside a compact slide anchor
    /// and drawings without room for the group and its cell identifiers.
    pub fn append_table(
        &mut self,
        slide: Position,
        origin: (i16, i16),
        widths: &[i32],
        heights: &[i32],
        cells: Vec<String>,
    ) -> Result<super::Target> {
        use crate::slide_order::{Error, Refusal};
        use crate::writer::table::{PositionedTable, build_table_spgr_container};
        self.stage(1, |tx| {
            let invalid = || Error::Refused(Refusal::InvalidElementValue {
                element: "table",
                reason: "use one text per cell and positive band sizes within the compact PPT anchor",
            });
            let grid = PositionedTable::grid(origin, widths, heights, cells).ok_or_else(invalid)?;
            tx.append_drawing(slide, grid.table.shape_count(), &|id| {
                build_table_spgr_container(&grid, id).map_err(|_| invalid())
            })
        })
    }

    /// Apply a reading direction or proofing language to all of a slide's
    /// speaker notes, including the final paragraph mark.
    ///
    /// # Errors
    ///
    /// Refuses a missing notes page or a body without one editable text box.
    pub fn set_notes_format(
        &mut self,
        slide: Position,
        direction: Option<crate::text_run::ParagraphTextDirection>,
        language: Option<crate::text_edit::TextLanguage>,
    ) -> Result<()> {
        self.stage(1, |tx| tx.set_notes_format(slide, direction, language))
    }

    /// Insert text before a zero-based paragraph, appending past the last
    /// paragraph or filling an empty body. Separate paragraphs with CR.
    /// The returned UTF-16 range includes the new final paragraph mark.
    ///
    /// # Errors
    ///
    /// Refuses empty text, a trailing paragraph mark, missing shapes and
    /// insertions whose fields or text annotations cannot be moved safely.
    pub fn insert_paragraphs(
        &mut self,
        target: super::Target,
        index: Position,
        text: &str,
    ) -> Result<std::ops::Range<usize>> {
        self.stage(1, |edit| edit.insert_paragraphs(target, index, text))
    }

    /// Apply linear gradients to distinct top-level shapes on one slide.
    ///
    /// # Errors
    ///
    /// Refuses missing or ambiguous shapes and changes to signed presentations.
    pub fn set_gradients(
        &mut self,
        slide: Position,
        changes: &[(Position, crate::slide_order::LinearGradient)],
    ) -> Result<()> {
        self.stage(changes.len(), |edit| {
            let fills = changes
                .iter()
                .map(|&(index, shade)| {
                    (
                        index,
                        crate::slide_order::DrawingChange::Gradient(shade),
                        None,
                    )
                })
                .collect::<Vec<_>>();
            edit.set_shape_fills(slide, &fills)
        })
    }

    /// Set linear gradients with optional uniform 16.16 opacity per shape.
    ///
    /// # Errors
    ///
    /// As for [`Self::set_gradients`]. Opacity must be between 0 and 65536.
    pub fn set_gradient_fills(
        &mut self,
        slide: Position,
        changes: &[(Position, crate::slide_order::LinearGradient, Option<i32>)],
    ) -> Result<()> {
        self.stage(changes.len(), |edit| {
            let fills = changes
                .iter()
                .map(|&(i, g, a)| (i, crate::slide_order::DrawingChange::Gradient(g), a))
                .collect::<Vec<_>>();
            edit.set_shape_fills(slide, &fills)
        })
    }

    /// Apply gradients, pictures, textures or patterns to distinct slide shapes.
    /// Each tuple specifies the shape, fill and optional uniform 16.16 opacity.
    /// To keep the existing paint, use a fill opacity scalar alone.
    ///
    /// # Errors
    ///
    /// Refuses repeated, missing or ambiguous shapes, other property changes
    /// and changes to signed presentations.
    pub fn set_shape_fills(
        &mut self,
        slide: Position,
        changes: &[(Position, crate::slide_order::DrawingChange, Option<i32>)],
    ) -> Result<()> {
        self.stage(changes.len(), |edit| edit.set_shape_fills(slide, changes))
    }

    /// Replace embedded pictures on top-level slide frames in one edit.
    /// Replacing an object or media frame with a picture detaches its object.
    /// Each source is a PNG, JPEG, BMP or TIFF file in memory.
    /// Matching images reuse their picture slots. Replacing the last live
    /// reference leaves the previous bytes in the Pictures stream because
    /// earlier user edits can still refer to those offsets. Replacement
    /// does not securely erase an image.
    ///
    /// # Errors
    ///
    /// Refuses missing, repeated, linked, or ambiguous frames and sources
    /// that do not fit the presentation's picture store.
    pub fn set_picture_sources(
        &mut self,
        sources: &[(crate::text_edit::Target, &[u8])],
    ) -> Result<()> {
        self.stage(sources.len(), |inner| {
            let frames = sources
                .iter()
                .map(|&(target, data)| (target, data, None))
                .collect::<Vec<_>>();
            inner.set_picture_sources(&frames)
        })
    }

    /// Replace pictures and optionally rename their frames in the same edit.
    /// The storage and retention rules of [`Self::set_picture_sources`] apply.
    ///
    /// # Errors
    ///
    /// As for [`Self::set_picture_sources`]. Names must be valid shape labels.
    pub fn set_picture_frames(
        &mut self,
        sources: &[(crate::text_edit::Target, &[u8], Option<&str>)],
    ) -> Result<()> {
        self.stage(sources.len(), |edit| edit.set_picture_sources(sources))
    }

    /// Set the explicit proofing language of a shape's UTF-16 range.
    /// The implicit final paragraph mark occupies one unit.
    ///
    /// # Errors
    ///
    /// Refuses missing or shared bodies, malformed language runs, ranges
    /// that split surrogate pairs, and changes to signed presentations.
    pub fn set_text_language(
        &mut self,
        target: crate::text_edit::Target,
        range: std::ops::Range<usize>,
        language: crate::text_edit::TextLanguage,
    ) -> Result<()> {
        self.stage(1, |inner| inner.set_text_language(target, range, language))
    }

    /// Insert a blank slide with a native slide name.
    ///
    /// # Errors
    ///
    /// As for [`Self::insert_slide`], also refusing invalid names.
    pub fn insert_named_slide(&mut self, position: Position, name: &str) -> Result<()> {
        self.stage(1, |inner| inner.insert_named_slide(position, Some(name)))
    }

    /// Insert consecutive slides, the first at `position`, with their
    /// layouts and the text of their title and body placeholders.
    ///
    /// A slide that is refused is the last one taken from `slides`. No slide
    /// is inserted then.
    ///
    /// # Errors
    ///
    /// As for [`Self::insert_slide`]. Also refuses missing master placeholders,
    /// invalid slide names and text that exceeds the binary text atom limit.
    pub fn insert_slides<'a>(
        &mut self,
        position: Position,
        slides: impl ExactSizeIterator<Item = NewSlide<'a>>,
    ) -> Result<()> {
        self.insert_slides_with_settings(position, slides.map(|slide| (slide, Default::default())))
    }

    /// Insert consecutive slides with timing and background settings in one revision.
    ///
    /// # Errors
    ///
    /// Returns the errors of [`Self::insert_slides`] or a refusal for a background
    /// requiring an existing picture or a picture store.
    pub fn insert_slides_with_settings<'a>(
        &mut self,
        position: Position,
        mut slides: impl ExactSizeIterator<Item = (NewSlide<'a>, crate::slide_order::SlideSettings<'a>)>,
    ) -> Result<()> {
        self.stage(slides.len(), |inner| {
            inner.insert_slides(position, &mut slides)
        })
    }

    /// Set a native slide name independently of the title placeholder.
    ///
    /// # Errors
    ///
    /// Refuses invalid names, ambiguous slide records and signed changes.
    pub fn set_slide_name(&mut self, position: Position, name: &str) -> Result<()> {
        self.stage(1, |inner| inner.set_slide_name(position, name))
    }

    /// Set the specified RGB entries in each active eight-color scheme.
    /// The index order is that of [`crate::ColorIndexKind`] from background
    /// to the followed hyperlink. Inherited slide schemes stay dormant.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous schemes, round-trip themes or mappings, pending
    /// slide insertions and changes to signed presentations.
    pub fn set_scheme_colors(&mut self, colors: [Option<[u8; 3]>; 8]) -> Result<()> {
        self.stage(1, |inner| inner.set_scheme_colors(colors))
    }

    /// Replace a main or title master's local opaque fill by master ID.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous backgrounds, missing dependencies and signed changes.
    pub fn set_master_background(&mut self, id: u32, rgb: [u8; 3]) -> Result<()> {
        self.stage(1, |inner| inner.set_master_background(id, rgb))
    }

    /// Edit the local background of a slide or master.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous drawings, missing master dependencies and incompatible fills.
    pub fn set_background(
        &mut self,
        target: crate::slide_order::BackgroundTarget,
        change: &crate::slide_order::BackgroundEdit,
    ) -> Result<()> {
        self.stage(1, |inner| inner.set_background(target, change))
    }

    /// Change the slide name of a main or title master.
    ///
    /// # Errors
    ///
    /// Refuses missing masters and invalid or ambiguous names.
    pub fn set_master_name(&mut self, id: u32, name: &str) -> Result<()> {
        self.stage(1, |inner| inner.set_master_name(id, name))
    }

    /// Set explicit tab stops on a paragraph with its own text ruler.
    ///
    /// # Errors
    ///
    /// Refuses invalid stops or a change that affects another paragraph.
    pub fn set_paragraph_tabs(
        &mut self,
        target: crate::text_edit::Target,
        paragraph: Position,
        tabs: &[crate::TextTabStop],
    ) -> Result<()> {
        self.set_paragraph_ruler(
            target,
            paragraph.get()..paragraph.get().saturating_add(1),
            None,
            None,
            Some(tabs),
        )
    }

    /// Set the ruler of a zero-based, half-open paragraph range. Offsets
    /// are in master units and the indent is relative to the left margin.
    ///
    /// # Errors
    ///
    /// Refuses invalid bounds or settings shared with unselected paragraphs.
    pub fn set_paragraph_ruler(
        &mut self,
        target: super::Target,
        paragraphs: std::ops::Range<usize>,
        margin: Option<i16>,
        indent: Option<i16>,
        tabs: Option<&[crate::TextTabStop]>,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.set_text_indentation(target, Some(paragraphs), margin, indent, tabs)
        })
    }
}

pub(crate) enum ObjectFrame {
    Append(crate::Anchor),
    Replace(Position),
}

impl Edit {
    /// Append an embedded OLE object with a picture preview to a slide.
    /// Supply the program's compound file storage and a compact anchor.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous drawings, invalid previews and unavailable identifiers.
    pub fn append_ole(
        &mut self,
        slide: Position,
        anchor: crate::Anchor,
        program: &str,
        storage: &[u8],
        preview: &PictureSource,
    ) -> Result<super::Target> {
        self.stage(1, |tx| {
            tx.write_ole(
                slide,
                ObjectFrame::Append(anchor),
                Some((program, storage)),
                Some(preview),
            )
        })
    }

    /// Replace an embedded object's program and storage, its preview, or both.
    ///
    /// # Errors
    ///
    /// Refuses linked objects, ambiguous frames and invalid previews.
    pub fn replace_ole(
        &mut self,
        target: super::Target,
        file: Option<(&str, &[u8])>,
        preview: Option<&PictureSource>,
    ) -> Result<()> {
        self.stage(1, |tx| {
            tx.write_ole(
                target.slide(),
                ObjectFrame::Replace(target.shape()),
                file,
                preview,
            )
            .map(drop)
        })
    }
}

impl Edit {
    /// Append a linked sound, a linked movie or an embedded WAVE with a poster.
    ///
    /// # Errors
    /// Refuses invalid media, posters and ambiguous drawings.
    pub fn append_media(
        &mut self,
        slide: Position,
        anchor: crate::Anchor,
        source: &Source,
        poster: &PictureSource,
        settings: Settings,
    ) -> Result<super::Target> {
        self.stage(1, |tx| {
            tx.write_media(
                slide,
                ObjectFrame::Append(anchor),
                Some(source),
                Some(poster),
                settings,
            )
        })
    }

    /// Update a media frame without changing other uses of its source.
    ///
    /// # Errors
    /// Refuses incompatible files, ambiguous frames and unsupported timing trees.
    pub fn replace_media(
        &mut self,
        target: super::Target,
        source: Option<&Source>,
        poster: Option<&PictureSource>,
        settings: Settings,
    ) -> Result<()> {
        self.stage(1, |tx| {
            tx.write_media(
                target.slide(),
                ObjectFrame::Replace(target.shape()),
                source,
                poster,
                settings,
            )
            .map(drop)
        })
    }
}

impl Edit {
    /// Replace or format all text of a group member. Child positions in
    /// `members` count from zero, as for [`Self::set_group_member`].
    ///
    /// # Errors
    ///
    /// Refuses ambiguous text owners and edits that would break text ranges.
    pub fn set_group_member_text(
        &mut self,
        group: super::Target,
        members: &[usize],
        text: Option<&str>,
        style: &crate::text_edit::TextStyle,
        language: Option<crate::text_edit::TextLanguage>,
    ) -> Result<()> {
        self.stage(1, |inner| {
            inner.member_text(group, members, text, style, language)
        })
    }
}

impl Edit {
    /// Move a newly appended slide drawing into a group at a zero-based
    /// sibling position, returning the drawing ID. The path starts on the
    /// slide and selects successive groups by zero-based drawing position.
    ///
    /// # Errors
    ///
    /// Refuses a missing group, an invalid position or a drawing that is
    /// not the last sibling on the slide.
    pub fn nest_drawing(
        &mut self,
        drawing: super::Target,
        groups: &[usize],
        at: usize,
    ) -> Result<u32> {
        self.stage(1, |tx| tx.nest_drawing(drawing, groups, at))
    }
}

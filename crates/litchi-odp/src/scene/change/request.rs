//! Native scene changes and their dispatch to the splice planner.
use super::{
    Attribute, Connector, Fragment, GraphicAttribute, NewPage, NewTextBox, ObjectKind, ObjectRef,
    PageSettings, PictureSource, Planner, Result, ShapeAction, SlideContent, StoryRef,
    TextPropertyUpdate, invalid, missing, properties_tag,
};
/// One edit of a scene, resolved against the scene it is planned on.
///
/// Positions in one [`crate::edit::Edit::splice_scene`] call all refer to
/// the scene before the call; two changes in one call must not touch the
/// same bytes.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum Change {
    /// Publish an area fill used by a graphic style in this splice.
    #[doc(hidden)]
    AreaFill {
        fill: Option<litchi_odf_common::drawing::resources::area::Fill>,
        flat: bool,
        angles: litchi_odf_common::drawing::resources::area::Angles,
        old: Vec<(GraphicAttribute, String)>,
        picture: Option<PictureSource>,
    },
    /// Set the presentation page layout reference without moving the slide's objects.
    SetPageLayout {
        /// Zero-based slide index.
        page: usize,
        /// Layout identifier, or `None` for a blank slide.
        name: Option<String>,
    },
    /// Append a line or attached connector with a local drawing style.
    InsertConnector {
        /// Zero-based page.
        page: usize,
        /// Endpoints and label.
        connector: Box<Connector>,
        /// Local graphic properties.
        properties: Vec<(GraphicAttribute, String)>,
    },
    /// Change glue points without replacing existing ID references into groups.
    #[doc(hidden)]
    SetMemberSites {
        object: ObjectRef,
        connector: Box<Connector>,
        sites: [Option<u32>; 2],
    },
    /// Edit the route or label of a connector.
    SetConnector {
        /// Existing line or connector.
        object: ObjectRef,
        /// Changes to its endpoints or label.
        connector: Box<Connector>,
    },
    /// Insert, delete or reorder elements of a framed table.
    EditGrid {
        /// Table frame.
        table: ObjectRef,
        /// Ordered siblings to change.
        axis: super::GridAxis,
        /// Zero-based source or insertion index.
        index: usize,
        /// The structural change.
        edit: super::GridEdit,
    },
    /// Combine a rectangular region without discarding the covered cells' content.
    MergeCells {
        /// Upper left cell.
        target: StoryRef,
        /// Column and row counts, including the anchor.
        span: [u16; 2],
    },
    /// Change one frame's table or one cell. Widths are comma-separated ODF lengths.
    SetTableProperties {
        /// The table frame, optionally with a cell position.
        target: StoryRef,
        /// The explicit values to write.
        properties: Vec<(super::super::TableAttribute, String)>,
    },

    /// Replace a story with plain paragraphs separated by `\n`.
    /// On a slide shape with a list each line keeps its paragraph's list
    /// level and style. Extra lines use the last paragraph as a template.
    SetStoryText {
        /// The story.
        story: StoryRef,
        /// The new text.
        text: String,
    },
    /// Replace one paragraph's content with plain text.
    SetParagraphText {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// The new text; `\n` is a line break, `\t` a tab.
        text: String,
    },
    /// Write a slide annotation as a checked element splice.
    WriteComment {
        /// Slide for a new comment.
        page: usize,
        /// Existing annotation in document order, or append when absent.
        index: Option<usize>,
        /// Only the comment fields to assign.
        annotation: Box<crate::annotation::Annotation>,
    },
    /// Append consecutive unnamed comments at one slide anchor.
    #[doc(hidden)]
    AppendComments {
        page: usize,
        comments: Vec<crate::annotation::Annotation>,
    },
    /// Add the missing speaker notes frame of a slide.
    InsertNotes {
        /// Zero-based slide index.
        page: usize,
        /// Speaker text, one paragraph per line.
        text: String,
    },
    /// Insert an independent text span in a paragraph.
    InsertRun {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based insertion position among runs.
        index: usize,
        /// The new text.
        text: String,
    },
    /// Replace one run's content with plain text.
    SetRunText {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position.
        run: usize,
        /// The new text.
        text: String,
    },
    /// Replace a paragraph or story using the original inline text positions.
    /// A nonempty list of matches specifies exact paragraph byte ranges.
    #[doc(hidden)]
    ReplaceInline {
        story: StoryRef,
        paragraph: Option<usize>,
        text: String,
        matches: Vec<std::ops::Range<usize>>,
    },
    /// Style the surviving runs at their positions after an inline edit.
    #[doc(hidden)]
    FormatInline {
        story: StoryRef,
        paragraph: Option<usize>,
        properties: TextPropertyUpdate,
    },
    /// Replace one matched piece of a link or its surrounding inline text.
    SetLinkPiece {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based inline run.
        run: usize,
        /// Position in the run's text pieces, including controls.
        piece: usize,
        /// Plain replacement text for that piece.
        text: String,
    },
    /// Replace the displayed text of one field run (`text:page-number`,
    /// `text:date`, `text:title`, ...), keeping its element and attributes:
    /// a field refresh. Bookmarks and other markers are refused.
    SetFieldText {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position.
        run: usize,
        /// The new text.
        text: String,
    },
    /// Set character formatting on a paragraph (`run: None`, through its
    /// paragraph style) or on one run: a `text:span`; plain text or a field,
    /// which a new span wraps; a hyperlink, whose content span carries
    /// it. A new automatic style derived from the node's own carries the
    /// properties; no existing style changes.
    SetTextProperties {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position, or `None` for the paragraph.
        run: Option<usize>,
        /// The properties to set.
        properties: TextPropertyUpdate,
    },
    /// Reorder or copy a paragraph or run with its original markup.
    TransferText {
        /// The element to transfer.
        from: super::TextPosition,
        /// The destination element or insertion position.
        to: super::TextPosition,
        /// Whether to move, exchange or copy the element.
        action: super::TextAction,
    },
    /// Insert a paragraph in the following paragraph's list context.
    InsertParagraphBefore {
        /// The story.
        story: StoryRef,
        /// Zero-based position of the following paragraph.
        index: usize,
        /// The text.
        text: String,
    },
    /// Insert a paragraph at a final position, styled like its neighbour.
    InsertParagraph {
        /// The story.
        story: StoryRef,
        /// Zero-based final position.
        index: usize,
        /// The text.
        text: String,
    },
    /// Remove one paragraph (with a list item or list it alone fills).
    RemoveParagraph {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
    },
    /// Remove a run and allow adjacent character data to join.
    RemoveRun {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position.
        run: usize,
    },
    /// Remove a run and keep the neighbouring runs independently addressable.
    RemoveRunKeepingBoundaries {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position.
        run: usize,
    },
    /// Set or remove an object attribute.
    SetAttribute {
        /// The object.
        object: ObjectRef,
        /// The attribute.
        attribute: Attribute,
        /// The new lexical value; `None` removes it (names only).
        value: Option<String>,
    },
    /// Derive a graphic style with the given ODF attribute values.
    SetGraphicProperties {
        /// Object receiving the style.
        object: ObjectRef,
        /// Local graphic properties. The text area's writing mode belongs
        /// to the drawing style's paragraph properties.
        properties: Vec<(GraphicAttribute, String)>,
    },
    /// Append a text box with graphic and paragraph styles.
    InsertStyledTextBox {
        /// Zero-based page position.
        page: usize,
        /// Frame geometry and text.
        text_box: Box<NewTextBox>,
        /// Graphic overrides.
        properties: Vec<(GraphicAttribute, String)>,
        /// Character formatting for all new paragraphs.
        format: TextPropertyUpdate,
        /// Explicit stacking order.
        z_index: Option<u32>,
        /// A `draw:transform` that states the position in place of the
        /// frame's `svg:x` and `svg:y`.
        transform: Option<String>,
    },
    /// Update slide-show settings while preserving custom shows.
    SetShow {
        /// Presentation attributes and their XML lexical values.
        properties: Vec<(super::super::ShowAttribute, String)>,
    },
    /// Edit the accessible title and description of a shape in place.
    SetShapeLabels {
        /// The target drawing.
        object: ObjectRef,
        /// The SVG title and description, leaving absent assignments alone.
        labels: [Option<String>; 2],
    },
    /// Replace a picture's alternative text, preserving its separate title.
    SetPictureAlt {
        /// The picture frame.
        object: ObjectRef,
        /// The new alternative text.
        alt: String,
    },
    /// Override the direct drawing-page settings of a slide.
    SetPageSettings {
        /// Zero-based page position.
        page: usize,
        /// Requested settings.
        settings: PageSettings,
    },
    /// Rename a page.
    SetPageName {
        /// Zero-based page position.
        page: usize,
        /// The new unique name.
        name: String,
    },
    /// Append a text box to a slide's objects.
    InsertTextBox {
        /// Zero-based page position.
        page: usize,
        /// The text box.
        text_box: NewTextBox,
    },
    /// Append an image frame to a slide.
    InsertPicture {
        /// Zero-based page position.
        page: usize,
        /// Optional drawing name.
        name: Option<String>,
        /// Position and extent in SVG x, y, width, height order.
        geometry: Box<[String; 4]>,
        /// A `draw:transform` that states the position in place of `svg:x`
        /// and `svg:y`.
        transform: Option<String>,
        /// Accessible description.
        alt: Option<String>,
        /// Package reference or inline binary data.
        source: PictureSource,
    },
    /// Place existing drawings inside a new drawing group.
    Group {
        /// Zero-based slide index.
        page: usize,
        /// At least two distinct zero-based positions in increasing order.
        members: Vec<usize>,
        /// Optional group name.
        name: Option<String>,
    },
    /// Dissolve a plain drawing group.
    Ungroup {
        /// The existing group.
        object: ObjectRef,
    },
    /// Remove an object.
    RemoveObject {
        /// The object.
        object: ObjectRef,
    },
    /// Reorder a whole page by its original object positions.
    #[doc(hidden)]
    Reorder { page: usize, order: Vec<usize> },
    /// Reorder disjoint drawing lists. An empty path selects the page.
    #[doc(hidden)]
    ReorderLists(Vec<(ObjectRef, Vec<usize>)>),
    /// Move a top-level object to a final z-order position.
    MoveObject {
        /// The object.
        object: ObjectRef,
        /// Zero-based final position among the page's objects.
        to: usize,
    },
    /// Exchange two top-level objects of one page.
    SwapObjects {
        /// One object.
        first: ObjectRef,
        /// The other object, on the same page.
        second: ObjectRef,
    },
    /// Insert a slide with optional placeholders and speaker notes.
    InsertSlide {
        /// Zero-based insertion position.
        index: usize,
        /// Name and model page.
        page: NewPage,
        /// Initial layout and text.
        content: Box<SlideContent>,
    },
    /// Insert a blank page at a final position.
    InsertPage {
        /// Zero-based final position.
        index: usize,
        /// The page.
        page: NewPage,
    },
    /// Remove a page; the last page cannot be removed.
    RemovePage {
        /// Zero-based page position.
        page: usize,
    },
    /// Move a page to a final position.
    MovePage {
        /// Zero-based page position.
        page: usize,
        /// Zero-based final position.
        to: usize,
    },
    /// Exchange two pages.
    SwapPages {
        /// One page.
        first: usize,
        /// The other page.
        second: usize,
    },
    /// Set (`href: Some`) a link run's target, and optionally its
    /// `office:title` (`title: Some(None)` removes it), or remove the link
    /// (`href: None`), keeping its content.
    SetRunLink {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position: a [`super::super::RunKind::Link`] run.
        run: usize,
        /// The new `xlink:href`, or `None` to unwrap the link.
        href: Option<String>,
        /// The new `office:title`; `None` keeps the current one.
        title: Option<Option<String>>,
    },
    /// Make a plain-text or span run a hyperlink: the run is wrapped in a
    /// `text:a` to `href`, with an optional `office:title`.
    LinkRun {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based run position: a text or span run.
        run: usize,
        /// The link target.
        href: String,
        /// The link's `office:title`.
        title: Option<String>,
    },
    /// Set (`Some`) or remove (`None`) what clicking an object does: its
    /// click listener (`office:event-listeners`), or the `draw:a` it sits in.
    SetShapeClick {
        /// The object.
        object: ObjectRef,
        /// The new action.
        click: Option<ShapeAction>,
    },
    /// Append a `text:line-break` to a paragraph.
    InsertLineBreak {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
    },
    /// Remove one `text:line-break` of a paragraph
    /// ([`super::super::parts::line_breaks`] order).
    RemoveLineBreak {
        /// The story.
        story: StoryRef,
        /// Zero-based paragraph position.
        paragraph: usize,
        /// Zero-based line-break position.
        index: usize,
    },
}

impl<'a> Planner<'a> {
    pub(super) fn change(&mut self, change: &'a Change) -> Result<()> {
        match change {
            Change::AreaFill { .. } => Ok(()),
            Change::SetMemberSites {
                object,
                connector,
                sites,
            } => {
                let shape = self.object(object)?;
                if shape.kind() != ObjectKind::Connector {
                    return Err(invalid("expected a connector"));
                }
                self.connector(object.page, Some(shape), connector, None, *sites)
            },
            Change::SetConnector { object, connector } => {
                let shape = self.object(object)?;
                if !matches!(shape.kind(), ObjectKind::Line | ObjectKind::Connector) {
                    return Err(invalid("expected a line or connector"));
                }
                self.connector(object.page, Some(shape), connector, None, [None; 2])
            },
            Change::InsertConnector {
                page,
                connector,
                properties,
            } if properties.is_empty() && self.drawings.is_empty() => {
                self.connector(*page, None, connector, None, [None; 2])
            },
            Change::SetTableProperties { .. } => {
                self.tables.push(change);
                Ok(())
            },
            Change::ReplaceInline {
                story,
                paragraph,
                text,
                matches,
            } => self.replace_inline(story, *paragraph, text, matches),
            Change::FormatInline {
                story,
                paragraph,
                properties,
            } => {
                let paragraphs = self.story(story)?.paragraphs();
                let mut character = properties.clone();
                character.align = None;
                character.attributes.retain(|(k, _)| !k.paragraph());
                for (i, p) in paragraphs.iter().enumerate() {
                    if paragraph.is_some_and(|at| at != i) {
                        continue;
                    }
                    self.set_text_properties(story, i, None, properties)?;
                    if !character.is_empty() {
                        for (j, r) in p.runs().iter().enumerate() {
                            if r.style_name().is_some()
                                || r.has_nested_styles()
                                || r.kind() == crate::scene::RunKind::Link
                            {
                                self.set_text_properties(story, i, Some(j), &character)?;
                            }
                        }
                    }
                }
                Ok(())
            },
            Change::SetStoryText { story, text } => self.set_story_text(story, text),
            Change::SetParagraphText {
                story,
                paragraph,
                text,
            } => self.set_paragraph_text(story, *paragraph, text),
            Change::WriteComment {
                page,
                index,
                annotation,
            } => {
                self.edits.extend(self.comments.splice(
                    *page,
                    *index,
                    std::slice::from_ref(annotation),
                )?);
                Ok(())
            },
            Change::AppendComments { page, comments } => {
                self.edits
                    .extend(self.comments.splice(*page, None, comments)?);
                Ok(())
            },
            Change::InsertNotes { page, text } => self.insert_notes(*page, text),
            Change::EditGrid {
                table,
                axis,
                index,
                edit,
            } => self.edit_grid(table, *axis, *index, edit),
            Change::MergeCells { target, span } => self.merge_cells(target, *span),
            Change::InsertRun {
                story,
                paragraph,
                index,
                text,
            } => self.insert_run(story, *paragraph, *index, text),
            Change::SetRunText {
                story,
                paragraph,
                run,
                text,
            } => self.set_run_text(story, *paragraph, *run, text),
            Change::SetLinkPiece {
                story,
                paragraph,
                run,
                piece,
                text,
            } => self.set_piece(story, *paragraph, *run, *piece, text),
            Change::SetFieldText {
                story,
                paragraph,
                run,
                text,
            } => self.set_field_text(story, *paragraph, *run, text),
            Change::SetTextProperties {
                story,
                paragraph,
                run,
                properties,
            } => self.set_text_properties(story, *paragraph, *run, properties),
            Change::InsertParagraph { story, index, text } => {
                self.insert_paragraph(story, *index, false, text, None)
            },
            Change::TransferText { from, to, action } => self.transfer_text(from, to, *action),
            Change::InsertParagraphBefore { story, index, text } => {
                self.insert_paragraph(story, *index, true, text, None)
            },
            Change::RemoveParagraph { story, paragraph } => {
                let removal = self.paragraph(story, *paragraph)?.removal.clone();
                self.push(removal, Fragment::Delete);
                Ok(())
            },
            Change::RemoveRun {
                story,
                paragraph,
                run,
            }
            | Change::RemoveRunKeepingBoundaries {
                story,
                paragraph,
                run,
            } => {
                if matches!(change, Change::RemoveRunKeepingBoundaries { .. }) {
                    self.separate_runs(story, *paragraph, *run)?;
                }
                let paragraph = self.paragraph(story, *paragraph)?;
                let run = paragraph.runs.get(*run).ok_or_else(|| missing("run"))?;
                self.push(run.range.clone(), Fragment::Delete);
                Ok(())
            },
            Change::SetAttribute {
                object,
                attribute,
                value,
            } => self.set_attribute(object, *attribute, value.as_deref()),
            Change::SetShow { properties } => {
                let prefix =
                    self.prefix(self.scene.prefixes.presentation.as_ref(), "presentation")?;
                let mut added = Vec::new();
                for (key, value) in properties {
                    if !self.scene.valid_show_value(*key, value) {
                        return Err(invalid("invalid slide-show setting or unknown start page"));
                    }
                    if self.scene.show_attribute(self.xml, *key).as_ref() == Some(value) {
                        continue;
                    }
                    let name = format!("{prefix}:{key}");
                    if let Some(tag) = &self.scene.settings_tag {
                        self.tag(tag, name, Some(value.clone()));
                    } else {
                        added.push((name, Some(value.clone())));
                    }
                }
                if !added.is_empty() {
                    let at = self.scene.body_end.ok_or_else(|| missing("presentation"))?;
                    self.push(
                        at..at,
                        Fragment::Markup(properties_tag(prefix, "settings", &added)),
                    );
                }
                Ok(())
            },
            Change::SetShapeLabels { object, labels } => {
                let shape = self.object(object)?;
                if labels.iter().flatten().any(|value| value.trim() != value) {
                    return Err(super::unsupported(
                        "shape labels cannot have outer whitespace",
                    ));
                }
                self.labels(shape, [labels[0].as_deref(), labels[1].as_deref()])
            },
            Change::SetPictureAlt { object, alt } => {
                let frame = self.object(object)?;
                if frame.content() != super::super::FrameContent::Image || alt.trim() != alt {
                    return Err(invalid(
                        "picture alt text requires an image and no outer whitespace",
                    ));
                }
                self.labels(frame, [None, Some(alt)])
            },
            Change::SetPageLayout { page, name } => {
                let page = self.page(*page)?;
                if page.layout() != name.as_deref() {
                    let p =
                        self.prefix(self.scene.prefixes.presentation.as_ref(), "presentation")?;
                    self.tag(
                        &page.start_tag,
                        format!("{p}:presentation-page-layout-name"),
                        name.clone(),
                    );
                }
                Ok(())
            },
            Change::SetPageName { page, name } => self.set_page_name(*page, name),
            Change::InsertPicture {
                page,
                name,
                geometry,
                transform,
                alt,
                source,
            } => self.insert_picture(
                *page,
                name.as_deref(),
                geometry,
                transform.as_deref(),
                alt.as_deref(),
                source,
            ),
            Change::InsertTextBox { page, text_box } => {
                self.insert_text_box(*page, text_box, None, None, None, None)
            },
            Change::SetPageSettings { .. }
            | Change::InsertConnector { .. }
            | Change::InsertStyledTextBox { .. }
            | Change::SetGraphicProperties { .. } => {
                self.drawings.push(change);
                Ok(())
            },
            Change::Group {
                page,
                members,
                name,
            } => self.group(*page, members, name.as_deref()),
            Change::Ungroup { object } => self.ungroup(object),
            Change::RemoveObject { object } => self.remove_object(object),
            Change::Reorder { page, order } => self.reorder(self.page(*page)?.objects(), order),
            Change::ReorderLists(lists) => {
                for (parent, order) in lists {
                    let siblings = if parent.path.is_empty() {
                        self.page(parent.page)?.objects()
                    } else {
                        self.object(parent)?.children()
                    };
                    self.reorder(siblings, order)?;
                }
                Ok(())
            },
            Change::MoveObject { object, to } => self.move_object(object, *to),
            Change::SwapObjects { first, second } => self.swap_objects(first, second),
            Change::InsertPage { index, page } => self.insert_page(*index, page, None),
            Change::InsertSlide {
                index,
                page,
                content,
            } => self.insert_page(*index, page, Some(content)),
            Change::RemovePage { page } => self.remove_page(*page),
            Change::MovePage { page, to } => self.move_page(*page, *to),
            Change::SwapPages { first, second } => self.swap_pages(*first, *second),
            Change::SetRunLink {
                story,
                paragraph,
                run,
                href,
                title,
            } => self.link_run(
                story,
                *paragraph,
                *run,
                href.as_deref(),
                title.as_ref().map(|s| s.as_deref()),
                false,
            ),
            Change::SetShapeClick { object, click } => self.set_shape_click(object, click.as_ref()),
            Change::LinkRun {
                story,
                paragraph,
                run,
                href,
                title,
            } => self.link_run(
                story,
                *paragraph,
                *run,
                Some(href),
                Some(title.as_deref()),
                true,
            ),
            Change::InsertLineBreak { story, paragraph } => {
                self.insert_line_break(story, *paragraph)
            },
            Change::RemoveLineBreak {
                story,
                paragraph,
                index,
            } => {
                let paragraph = self.paragraph(story, *paragraph)?;
                let breaks = super::super::parts::line_breaks(self.xml, paragraph);
                let range = breaks
                    .get(*index)
                    .cloned()
                    .ok_or_else(|| missing("line break"))?;
                self.push(range, Fragment::Delete);
                Ok(())
            },
        }
    }
}

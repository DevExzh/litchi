//! Scratch space for consecutive edits with stable paragraph numbering.
//! The package drops the index before handing out unrestricted mutable access.

use super::{
    Edit, Error, ParagraphPositions, Refusal, Result, SourceParagraph, SourceSpan, Story,
    TextTarget, paragraph_span, resolve_target, source_text_and_paragraphs,
};

#[derive(Clone, Default)]
pub(super) enum Index {
    #[default]
    Empty,
    Text(ParagraphPositions),
    Formatting(Option<Formatting>),
}

#[derive(Clone)]
pub(super) struct Formatting {
    pub(super) paragraphs: Vec<SourceParagraph>,
    pub(super) field_free: bool,
    pub(super) revision_free: bool,
    coverage_checked: bool,
}

impl Edit {
    pub(crate) fn clear_index(&mut self) {
        self.index = Index::Empty;
    }

    pub(crate) fn take_positions(&mut self) -> Option<ParagraphPositions> {
        match std::mem::take(&mut self.index) {
            Index::Text(positions) => Some(positions),
            _ => None,
        }
    }

    pub(crate) fn store_positions(&mut self, positions: Option<ParagraphPositions>) {
        self.index = positions.map_or(Index::Empty, Index::Text);
    }

    pub(crate) fn formatting(&mut self) -> &mut Self {
        if !matches!(self.index, Index::Formatting(_)) {
            self.index = Index::Formatting(None);
        }
        self
    }

    pub(super) const fn format_index(&self) -> Option<&Formatting> {
        match &self.index {
            Index::Formatting(index) => index.as_ref(),
            _ => None,
        }
    }

    /// The text of a formatting target. A section break at its start keeps
    /// its own formatting, as the separate paragraph that Word shows.
    pub(super) fn format_span(&mut self, target: TextTarget) -> Result<SourceSpan> {
        let mut span = self.addressed_span(target)?;
        self.skip_section_breaks(&mut span)?;
        Ok(span)
    }

    fn addressed_span(&mut self, target: TextTarget) -> Result<SourceSpan> {
        let missing = Error::Refused(Refusal::TargetNotFound);
        let position = match target {
            TextTarget::BodySpan {
                paragraph,
                start,
                end,
            } if start < end => paragraph,
            TextTarget::StoryParagraph {
                story: Story::Main,
                position,
            } => position,
            _ => return resolve_target(&self.editor, target),
        };
        let Index::Formatting(index) = &mut self.index else {
            return resolve_target(&self.editor, target);
        };
        let index = match index {
            Some(index) => index,
            None => {
                let (text, paragraphs) = source_text_and_paragraphs(&self.editor)?;
                // Character assignments change neither field delimiters nor
                // revision markers. Keep the full checks on marked sources.
                let field_free = self.editor.main_field_markers().is_empty()
                    && !text.as_bytes().iter().any(|b| matches!(b, 0x13..=0x15));
                let revision_free = self.editor.revisions().is_ok_and(|r| r.is_empty());
                index.insert(Formatting {
                    paragraphs,
                    field_free,
                    revision_free,
                    coverage_checked: false,
                })
            },
        };
        let source = index.paragraphs.get(position.get()).ok_or(missing)?;
        if let TextTarget::BodySpan { start, end, .. } = target {
            return paragraph_span(source, target, start, end);
        }
        Ok(SourceSpan {
            target,
            start_cp: source.start_cp,
            end_cp: source.end_cp,
            text: source.text.clone(),
        })
    }

    // Formatting can split or merge CHPX runs, but the set of physical
    // text bytes and the gaps between covered ranges stay unchanged.
    pub(super) fn can_format_run(&mut self, start: u32, end: u32) -> Result<bool> {
        let Index::Formatting(Some(index)) = &mut self.index else {
            return self
                .editor
                .can_format_run(start, end)
                .map_err(Error::Invalid);
        };
        if index.coverage_checked {
            return self
                .editor
                .can_format_next_run(start, end)
                .map_err(Error::Invalid);
        }
        index.coverage_checked = self
            .editor
            .can_format_run(start, end)
            .map_err(Error::Invalid)?;
        Ok(index.coverage_checked)
    }

    pub(super) fn revision_free(&self) -> bool {
        self.format_index().is_some_and(|index| index.revision_free)
    }
}

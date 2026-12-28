//! Coalesced paragraph layout edits.

use super::{Edit, Position, Result, body_text};

/// A sequence of direct paragraph assignments with stable text positions.
/// A commit retains exact snapshots, including any external PAPX data.
pub struct ParagraphLayouts {
    edit: Edit<'static>,
    pending: Option<Box<body_text::Layouts>>,
    direct: Option<Box<body_text::Layouts>>,
    first: bool,
}

impl ParagraphLayouts {
    /// Start a group of paragraph edits on an existing transaction.
    pub fn new(edit: Edit<'static>) -> Self {
        Self {
            edit,
            pending: None,
            direct: None,
            first: true,
        }
    }

    /// The size of the immutable transaction source.
    pub fn source_len(&mut self) -> Result<usize> {
        Ok(self.edit.source_bytes()?.len())
    }

    /// Set one paragraph's direct values. Returns whether its layout changed.
    ///
    /// # Errors
    ///
    /// Refuses tracked paragraphs, malformed modifiers or conflicting values.
    pub fn set(
        &mut self,
        position: Position,
        values: &[body_text::ParagraphValue],
    ) -> Result<bool> {
        if self.pending.is_none() && !values.iter().any(body_text::ParagraphValue::decoration) {
            let before = self.edit.changes()?.len();
            let inner = self.edit.inner_mut()?;
            // A single set also uses this path. Start retaining the page
            // and paragraph indexes only when a second assignment arrives.
            if self.first {
                self.first = false;
            } else if self.direct.is_none() {
                self.direct = body_text::Layouts::new(inner).ok().map(Box::new);
            }
            if let Some(direct) = &mut self.direct {
                if let Some(changed) = direct.stage_direct(inner, position, values)? {
                    return Ok(changed);
                }
                direct.publish_direct(inner)?;
                // Many changed texts would each rewrite the page list. The
                // group writes them once.
                if direct.is_divided() {
                    return self.set_with_style(position, None, values);
                }
            }
            self.edit.set_paragraph_values(position, values)?;
            return Ok(self.edit.changes()?.len() != before);
        }
        self.set_with_style(position, None, values)
    }

    /// Stage a paragraph style and its direct layout together.
    ///
    /// # Errors
    ///
    /// Refuses invalid style references and the same dependencies as [`Self::set`].
    #[inline(never)]
    pub fn set_with_style(
        &mut self,
        position: Position,
        style: Option<u16>,
        values: &[body_text::ParagraphValue],
    ) -> Result<bool> {
        self.flush_direct()?;
        let inner = self.edit.inner_mut()?;
        let pending = match &mut self.pending {
            Some(pending) => pending,
            None => self
                .pending
                .insert(Box::new(body_text::Layouts::new(inner)?)),
        };
        Ok(pending.stage(inner, position, style, values)?)
    }

    fn flush_direct(&mut self) -> Result<()> {
        if let Some(direct) = &mut self.direct {
            direct.publish_direct(self.edit.inner_mut()?)?;
            self.direct = None;
        }
        Ok(())
    }

    /// Access the transaction before staging any layouts.
    pub fn edit_mut(&mut self) -> Result<&mut Edit<'static>> {
        if self.pending.is_some() {
            return Err(body_text::Error::Conflict.into());
        }
        self.flush_direct()?;
        Ok(&mut self.edit)
    }

    /// Repack the changed pages and return the transaction for publication.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous page ownership and unrepresentable layouts.
    pub fn finish(mut self) -> Result<Edit<'static>> {
        self.flush_direct()?;
        if let Some(pending) = self.pending {
            pending.apply(self.edit.inner_mut()?)?;
        }
        Ok(self.edit)
    }
}

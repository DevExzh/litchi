//! Coalesced paragraph layout edits.

use super::{Edit, Position, Result, body_text};

/// A sequence of direct paragraph assignments with stable text positions.
/// A commit retains exact snapshots, including any external PAPX data.
pub struct ParagraphLayouts {
    edit: Edit<'static>,
    pending: Option<Box<body_text::Layouts>>,
}

impl ParagraphLayouts {
    /// Start a group of paragraph edits on an existing transaction.
    pub fn new(edit: Edit<'static>) -> Self {
        Self {
            edit,
            pending: None,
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
        use body_text::ParagraphValue as V;
        if self.pending.is_none()
            && !values.iter().any(|v| {
                matches!(
                    v,
                    V::Border(..)
                        | V::Shading(_)
                        | V::Pattern(_)
                        | V::Foreground(_)
                        | V::Background(_)
                        | V::Tab(_)
                        | V::SnapToGrid(_)
                        | V::AdjustRightIndent(_)
                )
            })
        {
            let before = self.edit.changes()?.len();
            self.edit.set_paragraph_values(position, values)?;
            return Ok(self.edit.changes()?.len() != before);
        }
        let inner = self.edit.inner_mut()?;
        let pending = match &mut self.pending {
            Some(pending) => pending,
            None => self
                .pending
                .insert(Box::new(body_text::Layouts::new(inner)?)),
        };
        Ok(pending.stage(inner, position, None, values)?)
    }

    /// Access the transaction before staging any layouts.
    pub fn edit_mut(&mut self) -> Result<&mut Edit<'static>> {
        if self.pending.is_some() {
            return Err(body_text::Error::Conflict.into());
        }
        Ok(&mut self.edit)
    }

    /// Repack the changed pages and return the transaction for publication.
    ///
    /// # Errors
    ///
    /// Refuses ambiguous page ownership and unrepresentable layouts.
    pub fn finish(mut self) -> Result<Edit<'static>> {
        if let Some(pending) = self.pending {
            pending.apply(self.edit.inner_mut()?)?;
        }
        Ok(self.edit)
    }
}

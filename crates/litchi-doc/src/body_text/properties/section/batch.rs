//! Stage section modifiers without serializing the document per command.
use super::{
    Edit, Error, Origin, Position, Refusal, Result, SectionValue, document_values, encode_layout,
    notes,
};
use crate::package::edit::DocumentSettings;

#[derive(Default)]
pub(crate) struct SectionChanges {
    sections: Vec<(u32, u32, Vec<u8>)>,
    changed: Vec<bool>,
    dop: Option<Vec<u8>>,
}

impl SectionChanges {
    pub(crate) fn set(
        &mut self,
        edit: &mut Edit,
        settings: DocumentSettings,
        section: Option<(Position, &[SectionValue])>,
    ) -> Result<bool> {
        let editor = &edit.editor;
        let mut dop = if settings == DocumentSettings::default() {
            None
        } else {
            let prior = match self.dop.as_deref() {
                Some(bytes) => bytes,
                None => editor.dop_bytes().map_err(Error::Invalid)?,
            };
            document_values(
                prior,
                editor.dop_pointers().map_err(Error::Invalid)?,
                settings,
            )?
        };
        let mut changed = false;
        if let Some((position, values)) = section {
            if self.sections.is_empty() {
                self.sections = editor.sections().map_err(Error::Invalid)?;
                self.changed.resize(self.sections.len(), false);
            }
            let count = self.sections.len();
            let (_, _, before) = self
                .sections
                .get_mut(position.get())
                .ok_or(Error::Refused(Refusal::SectionNotFound))?;
            let origin = if editor.document_wide_notes().map_err(Error::Invalid)? {
                Origin::DocumentNotes
            } else {
                Origin::Existing
            };
            let after = encode_layout(before, values, origin)?;
            if let Some(bytes) = notes::update(
                editor,
                count,
                before,
                values,
                dop.as_deref().or(self.dop.as_deref()),
            )? {
                dop = Some(bytes);
            }
            if let Some(after) = after {
                *before = after;
                self.changed[position.get()] = true;
                changed = true;
            }
        }
        if dop.is_some() {
            self.dop = dop;
            changed = true;
        }
        Ok(changed)
    }

    pub(crate) fn apply(self, edit: &mut Edit) -> Result<()> {
        let sections = self.changed.contains(&true);
        if !sections && self.dop.is_none() {
            return Ok(());
        }
        edit.ensure_operation_capacity()?;
        for (i, dirty) in self.changed.into_iter().enumerate() {
            if dirty {
                edit.editor
                    .stage_section_grpprl(i, &self.sections[i].2)
                    .map_err(Error::Invalid)?;
            }
        }
        if sections {
            edit.editor.finish_sections().map_err(Error::Invalid)?;
        }
        edit.editor
            .append_section_layout(None, self.dop.as_deref())
            .map_err(Error::Invalid)?;
        edit.editor.commit().map_err(Error::Invalid)?;
        edit.auxiliary_operations += 1;
        edit.auxiliary_changed = true;
        Ok(())
    }
}

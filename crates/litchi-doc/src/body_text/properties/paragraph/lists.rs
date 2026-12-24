//! Resolve an assignment against staged PAPXs and the existing list tables.
use super::{Edit, Error, ParagraphProperties, ParagraphValue, Refusal, Result, papx_style};
use crate::parts::{
    numbering::{ListChanges, NewList},
    styles::StyleSheet,
};

const INVALID: Error = Error::Refused(Refusal::InvalidProperty);
const UNAVAILABLE: Error = Error::Refused(Refusal::ParagraphLayoutDependency);

fn binding(sheet: &StyleSheet, papx: &[u8]) -> Result<Option<(u16, u8)>> {
    let p = ParagraphProperties::cascade_styles(
        Some(papx_style(papx)?),
        &papx[2..],
        sheet,
        &mut crate::ToleranceReport::default(),
    )
    .map_err(Error::Invalid)?;
    let level = p.list_level.unwrap_or(0);
    Ok(p.list_format_override
        .filter(|i| !matches!(i, 0 | -2047) && level < 9 && !p.in_table)
        .map(|i| (i.unsigned_abs(), level)))
}

impl ListChanges {
    pub(super) fn new(edit: &Edit) -> Result<Self> {
        Ok(Self {
            stored: edit.editor.list_tables().map_err(|_error| UNAVAILABLE)?,
            names: None,
            added: Vec::new(),
        })
    }

    fn format(&self, id: u16, level: u8) -> Option<(bool, u32)> {
        let original = self.stored.overrides().len();
        if usize::from(id) <= original {
            let b = self.stored.bind_paragraph(i16::try_from(id).ok()?, level)?;
            return Some((b.effective_level().is_bullet(), b.effective_start_at()));
        }
        let &NewList {
            bullet,
            level: restart,
            start,
        } = self.added.get(usize::from(id) - original - 1)?;
        Some((bullet, if restart == level { start.into() } else { 1 }))
    }

    pub(super) fn resolve(
        &self,
        value: &mut ParagraphValue,
        sheet: &StyleSheet,
        before: &[u8],
        mut previous: impl FnMut() -> Result<Option<Vec<u8>>>,
    ) -> Result<Option<NewList>> {
        let ParagraphValue::List {
            id,
            level,
            bullet,
            start,
            adding,
        } = *value
        else {
            return Err(INVALID);
        };
        if level.is_some_and(|v| v > 8)
            || start.is_some_and(|v| v > 32767)
            || id.is_some_and(|v| v > 2046)
        {
            return Err(INVALID);
        }
        let current = if adding {
            None
        } else {
            binding(sheet, before)?
        };
        let depth = level.or(current.map(|b| b.1)).unwrap_or(0);
        let mut new_list = None;
        let selected = if let Some(id) = id {
            if id == 0 {
                if level.is_some() || start.is_some() || bullet.is_some() {
                    return Err(INVALID);
                }
            } else {
                let (kind, first) = self.format(id, depth).ok_or_else(|| {
                    if depth != 0 && self.format(id, 0).is_some() {
                        Error::Refused(Refusal::ParagraphLayoutConflict {
                            control: "a single-level list",
                        })
                    } else {
                        UNAVAILABLE
                    }
                })?;
                if bullet.is_some_and(|v| v != kind) || start.is_some_and(|v| u32::from(v) != first)
                {
                    return Err(UNAVAILABLE);
                }
            }
            id
        } else if bullet.is_none() && start.is_none() {
            let (id, _) = current.ok_or(UNAVAILABLE)?;
            self.format(id, depth).ok_or(UNAVAILABLE)?;
            id
        } else {
            let kind = bullet.unwrap_or(false);
            let mut reuse = current.and_then(|(id, _)| {
                let (is_bullet, first) = self.format(id, depth)?;
                (bullet.is_none_or(|b| b == is_bullet)
                    && start.is_none_or(|s| u32::from(s) == first))
                .then_some(id)
            });
            if reuse.is_none() && start.is_none() {
                while let Some(prior) = previous()? {
                    let Some((id, lvl)) = binding(sheet, &prior)? else {
                        break;
                    };
                    if adding && lvl > depth {
                        continue;
                    }
                    if self.format(id, lvl).is_some_and(|f| f.0 == kind)
                        && (lvl == depth || self.format(id, depth).is_some_and(|f| f.0 == kind))
                    {
                        reuse = Some(id);
                    }
                    break;
                }
            }
            if let Some(id) = reuse {
                id
            } else {
                new_list = Some(NewList {
                    bullet: kind,
                    level: depth,
                    start: start.unwrap_or(1),
                });
                // [MS-DOC] 2.6.2 reserves 0x07ff and above for sprmPIlfo.
                u16::try_from(self.stored.overrides().len() + self.added.len() + 1)
                    .ok()
                    .filter(|&n| n < 2047)
                    .ok_or(UNAVAILABLE)?
            }
        };
        *value = ParagraphValue::List {
            id: Some(selected),
            level: Some(depth),
            bullet: None,
            start: None,
            adding: false,
        };
        Ok(new_list)
    }
}

impl Edit {
    pub(crate) fn write_list_override(
        &mut self,
        index: usize,
        definition: usize,
        starts: &[(u8, u32)],
    ) -> Result<()> {
        self.ensure_operation_capacity()?;
        if self
            .editor
            .write_list_override(index, definition, starts)
            .map_err(|_error| UNAVAILABLE)?
        {
            self.auxiliary_changed = true;
            self.auxiliary_operations += 1;
        }
        Ok(())
    }
}

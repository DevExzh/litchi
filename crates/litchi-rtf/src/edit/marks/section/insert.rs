//! Append section definitions at whole paragraph boundaries. Sharing the
//! paragraph map keeps a replay with many sections to one source pass.

use super::{Error, SectionValue, section_control};
use crate::edit::{
    Commit, Edit, ensure_changed_publication_allowed, header, producer_paragraphs,
    same_source_runs, splice_body_ranges,
};

fn ambiguous() -> Error {
    Error::unsupported_source("RTF sections need ordered boundaries between whole body paragraphs")
}

impl Edit {
    /// Append sections in document order. Each position counts preceding
    /// body paragraphs. The first definition starts at zero.
    ///
    /// # Errors
    /// Refuses ambiguous section boundaries, protected sources, invalid
    /// settings, edits outside the configured limits and failed readback.
    pub fn append_sections(
        mut self,
        additions: &[(usize, Vec<SectionValue>)],
    ) -> Result<Commit, Error> {
        if self.operation_count() != 0 || additions.is_empty() {
            return Err(Error::PatchConflict);
        }
        self.ensure_operation_room_for(additions.len())?;
        let old = self.source.clone();
        ensure_changed_publication_allowed(&old)?;
        let bytes = old.source_bytes().ok_or_else(ambiguous)?;
        let head = header::layout(bytes)?;
        let first = head.group.map_or(head.insertion, |g| g.end);
        let ranges = if additions.iter().any(|(p, _)| *p > 0) {
            producer_paragraphs::paragraph_ranges(
                &old,
                std::str::from_utf8(bytes).map_err(|_| ambiguous())?,
            )?
        } else {
            Vec::new()
        };
        let mut edits = Vec::with_capacity(additions.len());
        let mut last = None;
        for (i, (p, values)) in additions.iter().enumerate() {
            let initial = i == 0 && old.sections().is_empty();
            if initial != (*p == 0) || last.is_some_and(|n| n >= *p) {
                return Err(ambiguous().at_update(i));
            }
            last = Some(*p);
            let at = if initial {
                first
            } else {
                ranges
                    .get(p - 1)
                    .ok_or_else(|| ambiguous().at_update(i))?
                    .end
            };
            let mut text = String::from(if initial { r"\sectd" } else { r"\sect\sectd" });
            for &value in values {
                value.validate().map_err(|e| e.at_update(i))?;
                text.push_str(&section_control(value).0);
            }
            text.push(' ');
            self.charge_replacement(text.len())
                .map_err(|e| e.at_update(i))?;
            edits.push((at..at, text.into_bytes()));
        }
        let out = splice_body_ranges(bytes, &edits, old.limits())?;
        let new = crate::Package::from_bytes_with_options(&out, old.options())?;
        if old.text() != new.text()
            || !same_source_runs(&old, &new)
            || old.paragraph_count() != new.paragraph_count()
            || new.sections().len() != old.sections().len() + additions.len()
            || old.sections().iter().zip(new.sections()).any(|(a, b)| {
                a.properties != b.properties
                    || a.headers_footers.len() != b.headers_footers.len()
                    || a.headers_footers
                        .iter()
                        .zip(&b.headers_footers)
                        .any(|(l, r)| l.header_type != r.header_type || l.text() != r.text())
            })
        {
            return Err(ambiguous());
        }
        for (i, ((_, values), section)) in additions
            .iter()
            .zip(new.sections().iter().skip(old.sections().len()))
            .enumerate()
        {
            let mut expected = section.properties.clone();
            for &value in values {
                value.apply(&mut expected);
            }
            if section.properties != expected {
                return Err(ambiguous().at_update(i));
            }
        }
        Ok(Commit::new(self.source, new, additions.len(), Vec::new()))
    }
}

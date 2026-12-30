//! Collect a whole annotation before assigning a new body to the copy.
use super::{
    Docx, Result,
    identity::{Copy, Reserved},
    refusal,
};
use litchi_docx::document::substitute::StoryKind;
use std::collections::HashMap;

#[derive(Default)]
pub(super) struct Notes(HashMap<(StoryKind, u32), (u32, u8)>);

impl Notes {
    #[inline(never)]
    pub(super) fn reference(
        &mut self,
        local: &[u8],
        old: &str,
        ids: &mut Reserved,
    ) -> Result<String> {
        use StoryKind::{Comments, Endnotes, Footnotes};
        let (kind, flag) = match local {
            b"bookmarkStart" | b"bookmarkEnd" => {
                return Err(refusal(
                    "copy the bookmarked content in Word or remove the bookmark first",
                ));
            },
            b"footnoteReference" => (Footnotes, 4),
            b"endnoteReference" => (Endnotes, 4),
            b"commentRangeStart" => (Comments, 1),
            b"commentRangeEnd" => (Comments, 2),
            b"commentReference" => (Comments, 4),
            _ => {
                return Err(refusal(
                    "copy content with range or revision identifiers in Word",
                ));
            },
        };
        let key = (
            kind,
            old.trim()
                .parse()
                .map_err(|_| refusal("repair the invalid note or comment identifier in Word"))?,
        );
        let (id, flags) = self.0.entry(key).or_default();
        if *flags == 0 {
            *id = ids.take()?;
        }
        if *flags & flag != 0 {
            return Err(refusal("repair duplicate note or comment markers in Word"));
        }
        *flags |= flag;
        Ok(id.to_string())
    }

    #[inline(never)]
    pub(super) fn apply(self, doc: &Docx, plan: &mut Copy) -> Result<()> {
        if self.0.is_empty() {
            return Ok(());
        }
        if self.0.values().any(|(_, mask)| !matches!(mask, 4 | 7)) {
            return Err(refusal("copy the whole comment range with its reference"));
        }
        let owner = doc.property_package()?;
        let edit = plan.graph.get_or_insert_with(|| owner.edit_opc());
        let ids = plan
            .ids
            .as_mut()
            .ok_or_else(|| refusal("missing note identifier inventory"))?;
        plan.bytes += edit.copy_annotations(&self.0, &mut || ids.take().ok())?;
        Ok(())
    }
}

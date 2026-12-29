//! Change the two numbering attributes without replacing the notes or
//! Writer's citation style references and continuation notices.
use super::{Body, BodyEdits, Ns, Result, apply_attribute, invalid, layout, page};
use crate::metadata::{Defaults, NoteNumbering};

impl BodyEdits {
    pub(super) fn note_numbering(
        &mut self,
        body: Body<'_>,
        held: &Defaults<'_>,
        changes: &[NoteNumbering; 2],
    ) -> Result<()> {
        let p = &body.tree.style_prefixes;
        for (i, &class) in ["footnote", "endnote"].iter().enumerate() {
            let change = changes[i];
            if change == NoteNumbering::default() {
                continue;
            }
            if body.has_rebound_prefixes() || held.notes.ambiguous[i] {
                return Err(invalid("ambiguous ODT notes configuration"));
            }
            let old = held.notes.tags[i];
            let mut tag = if old.is_empty() {
                let t = p.prefix(Ns::Text);
                format!("<{t}:notes-configuration {t}:note-class=\"{class}\"/>")
            } else {
                old.to_owned()
            };
            layout::bind(&mut tag, p, &[Ns::Text, Ns::Style]);
            if i == 0 && (old.is_empty() || change.start.is_some_and(|n| n > 1)) {
                if held.footnotes_restart() {
                    return Err(invalid(
                        "a noninitial footnote offset requires document numbering",
                    ));
                }
                apply_attribute(
                    &mut tag,
                    p,
                    Ns::Text,
                    "start-numbering-at",
                    Some("document"),
                );
            }
            if let Some(code) = change
                .format
                .or_else(|| (old.is_empty() && i == 1).then_some('i'))
            {
                if !matches!(code, '1' | 'I' | 'i' | 'A' | 'a') {
                    return Err(invalid("unknown note number format"));
                }
                apply_attribute(
                    &mut tag,
                    p,
                    Ns::Style,
                    "num-format",
                    Some(&code.to_string()),
                );
                apply_attribute(&mut tag, p, Ns::Style, "num-letter-sync", None);
            }
            if let Some(start) = change.start {
                let offset = start
                    .checked_sub(1)
                    .ok_or_else(|| invalid("note numbering starts at one or higher"))?;
                apply_attribute(
                    &mut tag,
                    p,
                    Ns::Text,
                    "start-value",
                    Some(&offset.to_string()),
                );
            }
            if old.is_empty() {
                self.named_inserts.push_str(&tag);
            } else {
                page::replace(body.styles, &mut self.named_splices, old, tag, None);
            }
        }
        Ok(())
    }
}

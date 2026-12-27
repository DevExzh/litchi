//! RTF stylesheet definitions.

use super::{Category, Result, StyleKind, Writer};

impl Writer<'_, '_, '_> {
    pub(super) fn styles(&mut self) -> Result<()> {
        if self.doc.styles.is_empty() {
            return Ok(());
        }
        self.raw("{\\stylesheet")?;
        for (i, s) in self.doc.styles.iter().enumerate() {
            let control = match s.kind {
                StyleKind::Paragraph => "s",
                StyleKind::Character => "*\\cs",
                StyleKind::Table => "*\\ts",
                StyleKind::Numbering => {
                    self.loss(Category::Styles)?;
                    continue;
                },
            };
            put!(self, "{{\\{control}{}", i + 1);
            if s.kind == StyleKind::Character {
                // Keep the paragraph's size when a character style sets only
                // the vertical position of a note reference.
                self.raw("\\additive")?;
            }
            if let Some(base) = s.based_on {
                put!(self, "\\sbasedon{}", base + 1);
            }
            if let Some(next) = s.next {
                put!(self, "\\snext{}", next + 1);
            }
            if let Some(link) = s.linked {
                put!(self, "\\slink{}", link + 1);
            }
            if s.hidden {
                self.raw("\\shidden")?;
            }
            if s.locked {
                self.raw("\\slocked")?;
            }
            if s.semi_hidden {
                self.raw("\\ssemihidden")?;
            }
            if s.unhide_when_used {
                self.raw("\\sunhideused")?;
            }
            if s.quick_format {
                self.raw("\\sqformat")?;
            }
            if let Some(priority) = s.priority {
                put!(self, "\\spriority{priority}");
            }
            // The cells state the text formatting of a table style, and Word
            // would switch its bold and the like off again.
            if s.kind != StyleKind::Table {
                self.para_props(&s.paragraph)?;
                if s.kind == StyleKind::Paragraph && s.run.size.is_none() {
                    let mut run = s.run.clone();
                    run.size = self.sized(Some(i), &s.run).size;
                    self.run_props(&run)?;
                } else {
                    self.run_props(&s.run)?;
                }
            }
            self.raw(" ")?;
            self.name(&s.name)?;
            self.raw(";}")?;
        }
        self.raw("}")
    }
}

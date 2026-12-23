//! Render a formatted paragraph in the same publication as its siblings.
use super::{
    Body, BodyEdits, ParagraphPropertyUpdate, Result, StyleFamily, TextPropertyUpdate, check_style,
    render_paragraph, xml,
};

impl BodyEdits {
    pub(super) fn formatted_paragraph(
        &mut self,
        body: Body<'_>,
        out: &mut String,
        text: &str,
        base: Option<&str>,
        properties: &(TextPropertyUpdate, ParagraphPropertyUpdate),
    ) -> Result<()> {
        xml::check_text(text, "paragraph text")?;
        if let Some(style) = base {
            check_style(body, style)?;
        }
        let (character, paragraph) = properties;
        character.validate()?;
        paragraph.validate()?;
        // Separate packaged adds allocate a fresh name for each paragraph.
        // A flat projection reuses identical generated declarations.
        if !self.styles.shared {
            self.styles.keys.clear();
        }
        let name = self.styles.derive(
            body,
            StyleFamily::Paragraph,
            base,
            Some(character),
            Some(paragraph),
        )?;
        render_paragraph(out, body.prefixes(), Some(&name), text);
        Ok(())
    }
}

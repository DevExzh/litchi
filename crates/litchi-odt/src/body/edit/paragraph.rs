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
        let derived;
        let style = if paragraph.numbering.is_some()
            && character.is_empty()
            && *paragraph
                == (ParagraphPropertyUpdate {
                    numbering: paragraph.numbering,
                    list_index: paragraph.list_index,
                    ..Default::default()
                }) {
            base
        } else {
            derived = self.styles.derive(
                body,
                StyleFamily::AppendedParagraph,
                base,
                Some(character),
                Some(paragraph),
            )?;
            Some(derived.as_str())
        };
        let label = paragraph
            .numbering
            .map(|n| {
                self.label(body, None, n, paragraph.list_index)
                    .map(|label| label.open)
            })
            .transpose()?
            .unwrap_or_default();
        out.push_str(&label);
        render_paragraph(out, body.prefixes(), style, text);
        if !label.is_empty() {
            out.push_str(&super::numbering::close(body, &label));
        }
        Ok(())
    }
}

impl super::StyleAllocator {
    pub(super) fn register_flat_paragraph(
        &mut self,
        body: Body<'_>,
        definition: String,
    ) -> Result<String> {
        // A separate flat edit searches from P1 for an identical declaration.
        // Remember the occupied names we passed, including ones that a later
        // paragraph may want to reuse. The allocator then scans each name once.
        if let Some(name) = self.keys.get(&definition) {
            return Ok(name.clone());
        }
        let first = self.counter + 1;
        let name = self.register(body, definition.clone(), "P", definition)?;
        if first < self.counter {
            let attr = format!("{}:name", body.prefixes().prefix(xml::Ns::Style));
            for number in first..self.counter {
                let id = format!("litchi_P{number}");
                if let Some(style) = body.automatic_style(&id)
                    && let Some((_, slot)) = xml::attribute_span(style.start_tag(), &attr)
                    && style.start_tag()[slot.clone()] == id
                {
                    let mut markup = style.xml().to_owned();
                    markup.replace_range(slot, "");
                    self.keys.entry(markup).or_insert(id);
                }
            }
        }
        Ok(name)
    }
}

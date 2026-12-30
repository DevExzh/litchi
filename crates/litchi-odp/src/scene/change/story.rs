//! Paragraph placement within a text story.
use super::{
    Fragment, Planner, Result, StoryRef, encode, invalid, paragraph_qname, template, unsupported,
};

impl Planner<'_> {
    pub(super) fn insert_paragraph(
        &mut self,
        reference: &StoryRef,
        index: usize,
        text: &str,
    ) -> Result<()> {
        let story = self.story(reference)?;
        let prefix = self.text_prefix()?;
        let content = encode(prefix, text)?.markup;
        if index > story.paragraphs.len() {
            return Err(invalid("the ODP paragraph position is outside the story"));
        }
        let Some(neighbour) = story
            .paragraphs
            .get(index.saturating_sub(1))
            .or_else(|| story.paragraphs.first())
        else {
            let markup = format!("<{prefix}:p>{content}</{prefix}:p>");
            if let Some(empty) = &story.empty {
                return self.expand(empty.clone(), &markup);
            }
            if story.insertion == usize::MAX {
                return Err(unsupported("this ODP text story has no insertion point"));
            }
            self.push(story.insertion..story.insertion, Fragment::Markup(markup));
            return Ok(());
        };
        let after = index > 0;
        let p_start = template(&self.xml[neighbour.start_tag.clone()])?;
        let p_name = paragraph_qname(&self.xml[neighbour.start_tag.clone()])?;
        let mut markup = String::new();
        let item = neighbour
            .wrappers
            .iter()
            .rev()
            .find(|wrapper| wrapper.item)
            .zip(neighbour.item.clone());
        let at = match item {
            Some((wrapper, range)) => {
                markup.push_str(&template(&self.xml[wrapper.start_tag.clone()])?);
                markup.push_str(&p_start);
                markup.push_str(&content);
                markup.push_str(&format!("</{p_name}></{}>", wrapper.qname));
                if after { range.end } else { range.start }
            },
            None => {
                markup.push_str(&p_start);
                markup.push_str(&content);
                markup.push_str(&format!("</{p_name}>"));
                if after {
                    neighbour.range.end
                } else {
                    neighbour.range.start
                }
            },
        };
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }
}

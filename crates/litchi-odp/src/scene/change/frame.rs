//! Append drawing frames to a slide.
use super::{Fragment, NewTextBox, Planner, Result, Story, escape_attribute, unsupported};

impl Planner<'_> {
    pub(super) fn insert_text_box(
        &mut self,
        index: usize,
        text_box: &NewTextBox,
        graphic: Option<&str>,
        paragraph: Option<&str>,
        z_index: Option<u32>,
    ) -> Result<()> {
        let page = self.page(index)?;
        let draw = self.prefix(self.scene.prefixes.draw.as_ref(), "drawing")?;
        let svg = self.prefix(self.scene.prefixes.svg.as_ref(), "SVG")?;
        let story = Story {
            range: 0..0,
            paragraphs: Vec::new(),
            replaceable: true,
            insertion: 0,
            empty: None,
        };
        let paragraphs = self.story_markup(&story, &text_box.text, paragraph)?;
        let mut markup = format!("<{draw}:frame");
        if let Some(name) = graphic {
            markup.push_str(&format!(r#" {draw}:style-name="{name}""#));
        }
        if let Some(z) = z_index {
            markup.push_str(&format!(r#" {draw}:z-index="{z}""#));
        }
        if let Some(name) = &text_box.name {
            markup.push_str(&format!(" {draw}:name=\"{}\"", escape_attribute(name)));
        }
        for (local, value) in ["x", "y", "width", "height"].iter().zip(&text_box.geometry) {
            markup.push_str(&format!(" {svg}:{local}=\"{}\"", escape_attribute(value)));
        }
        markup.push_str(&format!(
            "><{draw}:text-box>{paragraphs}</{draw}:text-box></{draw}:frame>"
        ));
        if page.empty {
            return self.expand(page.range.clone(), &markup);
        }
        let at = page
            .insertion
            .ok_or_else(|| unsupported("this ODP page has no insertion point"))?;
        self.push(at..at, Fragment::Markup(markup));
        Ok(())
    }
}

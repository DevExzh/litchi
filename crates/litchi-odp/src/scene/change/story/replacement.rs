//! Replace the text in existing list slots without flattening the outline.
use super::{Planner, Result, StartTag, invalid, paragraph_qname, template};
use crate::scene::{
    Story,
    markup::{append_text, escape_attribute, open_tag},
};
use quick_xml::{Reader, events::Event};

/// Copy the markup between two paragraphs without the indentation that flat
/// documents put between list elements. Authored fragments must be compact.
fn push_gap(out: &mut String, gap: &str) -> Result<()> {
    let mut reader = Reader::from_str(gap);
    reader.config_mut().allow_unmatched_ends = true;
    reader.config_mut().check_end_names = false;
    let mut start = 0;
    loop {
        let event = reader.read_event().map_err(|e| invalid(e.to_string()))?;
        let end = reader.buffer_position() as usize;
        match event {
            Event::Eof => return Ok(()),
            Event::Text(_) if gap[start..end].trim().is_empty() => {},
            _ => out.push_str(&gap[start..end]),
        }
        start = end;
    }
}

impl Planner<'_> {
    pub(in super::super) fn list_text(&mut self, story: &Story, text: &str) -> Result<String> {
        let mut out = String::with_capacity(text.len());
        let mut lines = story.replacement_lines(text).into_iter().peekable();
        let mut cursor = story.range.start;
        for (index, p) in story.paragraphs.iter().enumerate() {
            // The original gaps contain the list paths, restarts, and any
            // producer-specific markup between paragraphs.
            push_gap(&mut out, &self.xml[cursor..p.range.start])?;
            cursor = p.range.end;
            let raw = &self.xml[p.start_tag.clone()];
            let name = paragraph_qname(raw)?;
            let prefix = self.inline_prefix(&p.start_tag)?;
            let style = p.runs.first().and_then(|r| r.style_name());
            let line = |out: &mut String, value: &str| -> Result<()> {
                if let Some(style) = style {
                    out.push_str(&format!(
                        r#"<{prefix}:span {prefix}:style-name="{}">"#,
                        escape_attribute(style)
                    ));
                }
                append_text(out, prefix, value)?;
                if style.is_some() {
                    out.push_str(&format!("</{prefix}:span>"));
                }
                out.push_str(&format!("</{name}>"));
                Ok(())
            };
            let value = lines.next().expect("one line per retained paragraph");
            if p.text == value {
                out.push_str(&self.xml[p.range()]);
            } else if p.rich_text() && (!self.scene.inline.is_empty() || p.has_inline_objects()) {
                out.push_str(&self.inline_markup(p, value, &[])?);
            } else {
                out.push_str(&open_tag(raw)?);
                line(&mut out, value)?;
            }
            if lines.peek().is_none() {
                for skipped in &story.paragraphs[index + 1..] {
                    super::inline::control_notices(skipped.text(), "", &mut self.removed_inline);
                    for obj in &skipped.objects {
                        self.removed(obj)?;
                    }
                }
                self.finish_list(story, index, &mut out)?;
                return Ok(out);
            }
            if index + 1 == story.paragraphs.len() {
                // Extend an unnumbered continuation inside the same item.
                // A numbered sibling must not inherit a restart or an ID.
                let mut open = String::new();
                let mut close = String::new();
                if let Some(item) = &p.item
                    && let Some(w) = p.wrappers.last()
                    && !w.qname.ends_with("list-header")
                    && (index == 0 || !item.contains(&story.paragraphs[index - 1].range.start))
                {
                    push_gap(&mut out, &self.xml[cursor..item.end])?;
                    cursor = item.end;
                    let tag = StartTag::parse(&self.xml[w.start_tag.clone()])?;
                    let remove = tag
                        .key_of_local("start-value")
                        .map(|k| (k.to_owned(), None));
                    open = tag.write(remove.as_slice(), false, true);
                    close = format!("</{}>", w.qname);
                }
                open.push_str(&template(raw)?);
                for value in lines.by_ref() {
                    if out.len() + open.len() + close.len()
                        > litchi_odf_common::package::MAX_CONTENT_REPLACEMENT_BYTES
                    {
                        return Err(invalid("list text exceeds the ODP content size limit"));
                    }
                    out.push_str(&open);
                    line(&mut out, value)?;
                    out.push_str(&close);
                }
            }
        }
        push_gap(&mut out, &self.xml[cursor..story.range.end])?;
        Ok(out)
    }

    // Cut each unused branch at its first unshared wrapper. Keep closing
    // tags of the retained ancestors and comments between the branches.
    fn finish_list(&self, story: &Story, last: usize, out: &mut String) -> Result<()> {
        let kept = &story.paragraphs[last];
        let mut cursor = kept.range.end;
        for p in &story.paragraphs[last + 1..] {
            if p.range.start < cursor {
                continue;
            }
            if let Some(w) = p
                .wrappers
                .iter()
                .find(|w| w.start_tag.start >= kept.range.end)
            {
                push_gap(out, &self.xml[cursor..w.start_tag.start])?;
                cursor = self.wrapper_end(w.start_tag.start)?;
            } else {
                push_gap(out, &self.xml[cursor..p.range.start])?;
                cursor = p.range.end;
            }
        }
        push_gap(out, &self.xml[cursor..story.range.end])?;
        Ok(())
    }
}

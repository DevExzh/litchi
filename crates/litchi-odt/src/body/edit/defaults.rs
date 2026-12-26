//! Edit only the paragraph default. Explicit declarations on common or
//! automatic styles survive even when they repeat the old default.
use super::{
    Body, BodyEdits, Ns, Result, invalid, layout, named, page, push_property, rewrite_tag,
};
use crate::metadata::{Defaults, DefaultsUpdate};

impl BodyEdits {
    #[cold]
    #[inline(never)]
    pub(crate) fn set_defaults(
        &mut self,
        body: Body<'_>,
        held: Defaults<'_>,
        update: &DefaultsUpdate,
    ) -> Result<()> {
        let p = held.prefixes.as_ref().unwrap_or(&body.tree.style_prefixes);
        update.text.validate()?;
        update.paragraph.validate()?;
        let mut paragraph = update.paragraph.attributes();
        let mut text_attrs = update.text.attributes();
        if let Some(v) = update.hyphenate {
            text_attrs.push((Ns::Fo, "hyphenate", v.to_string()));
        }
        if let Some(v) = update.tab_stop {
            super::super::properties::check_length(v, "default tab stop", false)?;
            paragraph.push((Ns::Style, "tab-stop-distance", v.to_string()));
        }
        if let Some(v) = update.strict {
            paragraph.push((
                Ns::Style,
                "line-break",
                if v { "strict" } else { "normal" }.into(),
            ));
        }
        if let Some(v) = update.hanging {
            paragraph.push((
                Ns::Style,
                "punctuation-wrap",
                if v { "hanging" } else { "simple" }.into(),
            ));
        }
        if let Some(rtl) = update.rtl {
            paragraph.push((
                Ns::Style,
                "writing-mode",
                if rtl { "rl-tb" } else { "lr-tb" }.into(),
            ));
        }
        if let Some(align) = update.paragraph.align
            // The root distinguishes logical start/end from physical left/right.
            && let Some((_, _, v)) = paragraph
                .iter_mut()
                .find(|(_, name, _)| *name == "text-align")
        {
            *v = align.as_str().into();
        }
        let [style, para, text] = held.tags;
        let mut insert = String::new();
        for (local, tag, attrs) in [
            ("paragraph-properties", para, paragraph),
            ("text-properties", text, text_attrs),
        ] {
            if attrs.is_empty() {
                continue;
            }
            if tag.is_empty() {
                push_property(&mut insert, p, local, &attrs);
            } else {
                let changed = rewrite_tag(tag, p, &named::property_changes(&attrs));
                page::replace(body.styles, &mut self.named_splices, tag, changed, None);
            }
        }
        if style.is_empty() {
            if body.tree.common_insert.is_none() {
                return Err(invalid("missing ODT styles part"));
            }
            let s = p.prefix(Ns::Style);
            let mut tag = format!(r#"<{s}:default-style {s}:family="paragraph">"#);
            layout::declare(&mut tag, p);
            self.named_inserts
                .push_str(&format!("{tag}{insert}</{s}:default-style>"));
        } else {
            let mut tag = style.to_owned();
            layout::declare(&mut tag, p);
            page::replace(
                body.styles,
                &mut self.named_splices,
                style,
                tag,
                (!insert.is_empty()).then_some(insert),
            );
        }
        Ok(())
    }
}

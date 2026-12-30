//! Edit only the paragraph default. Explicit declarations on common or
//! automatic styles survive even when they repeat the old default.
use super::{
    Body, BodyEdits, Ns, Result, invalid, layout, named, page, push_property, rewrite_tag,
};
use crate::body::properties::push_token;
use crate::metadata::{Defaults, DefaultsUpdate};
use std::fmt::Write;

impl BodyEdits {
    #[cold]
    #[inline(never)]
    pub(crate) fn set_defaults(
        &mut self,
        body: Body<'_>,
        held: Defaults<'_>,
        index: &crate::metadata::defaults::Index,
        update: &DefaultsUpdate,
    ) -> Result<()> {
        if update.notes != [crate::metadata::NoteNumbering::default(); 2] {
            self.note_numbering(body, &held, &update.notes)?;
        }
        let p = held.prefixes.as_ref().unwrap_or(&body.tree.style_prefixes);
        update.text.validate()?;
        update.paragraph.validate()?;
        let mut paragraph = update.paragraph.attributes();
        let mut text_attrs = update.text.attributes();
        for &(ns, key, ref v) in &update.slots {
            push_token(&mut text_attrs, ns, key, v);
        }
        let mut declarations = String::new();
        if !self.styles.shared
            && let Some(scripts) = &update.text.scripts
        {
            let root = &body.tree.style_prefixes;
            let bindings = super::xml::Bindings::new(held.root, index.catalog(body.styles));
            let mut previous: Option<(&str, String)> = None;
            for (font, key) in scripts
                .fonts
                .iter()
                .zip(["font-name-asian", "font-name-complex"])
            {
                let Some(font) = font else { continue };
                let id = if let Some((old, id)) = &previous
                    && *old == font.as_str()
                {
                    String::clone(id)
                } else {
                    face(
                        body.styles,
                        root,
                        index,
                        &bindings,
                        font,
                        previous.as_ref().map(|(_, id)| id.as_str()),
                        &mut declarations,
                    )
                };
                previous = Some((font.as_str(), id.clone()));
                text_attrs.push((Ns::Style, key, id));
            }
        }
        if let Some(v) = update.hyphenate {
            push_token(
                &mut text_attrs,
                Ns::Fo,
                "hyphenate",
                if v { "true" } else { "false" },
            );
        }
        if let Some(v) = update.tab_stop {
            super::super::properties::check_length(v, "default tab stop", false)?;
            paragraph.push((Ns::Style, "tab-stop-distance", v.to_string()));
        }
        for (flag, key, yes, no) in [
            (update.strict, "line-break", "strict", "normal"),
            (update.hanging, "punctuation-wrap", "hanging", "simple"),
            (update.rtl, "writing-mode", "rl-tb", "lr-tb"),
        ] {
            if let Some(v) = flag {
                push_token(&mut paragraph, Ns::Style, key, if v { yes } else { no });
            }
        }
        if let Some(align) = update.paragraph.align
            // The root distinguishes logical start/end from physical left/right.
            && let Some((_, _, v)) = paragraph
                .iter_mut()
                .find(|(_, name, _)| *name == "text-align")
        {
            *v = align.as_str().into();
        }
        if paragraph.is_empty() && text_attrs.is_empty() && declarations.is_empty() {
            return Ok(());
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
                let scope = p
                    .scoped(tag)
                    .ok_or_else(|| invalid("ambiguous ODT property bindings"))?;
                let changed = rewrite_tag(tag, &scope, &named::property_changes(&attrs));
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
            let _ = write!(self.named_inserts, "{tag}{insert}</{s}:default-style>");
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
        if !declarations.is_empty() {
            if index.declarations.is_some() {
                let tag = index.catalog(body.styles);
                if tag.is_empty() {
                    return Err(invalid("invalid font face declaration"));
                }
                page::replace(
                    body.styles,
                    &mut self.named_splices,
                    tag,
                    tag.to_owned(),
                    Some(declarations),
                );
            } else {
                let office = body.tree.style_prefixes.prefix(Ns::Office);
                let xml =
                    format!("<{office}:font-face-decls>{declarations}</{office}:font-face-decls>");
                if index.common == 0 {
                    let mut splice = named::insert(body, std::mem::take(&mut self.named_inserts))?;
                    splice.bytes.insert_str(0, &xml);
                    self.named_splices.push(splice);
                } else {
                    self.named_splices.push(super::Splice {
                        range: index.common..index.common,
                        bytes: xml,
                        start_tag: false,
                    });
                }
            }
        }
        Ok(())
    }
}

// Word resolves the Asian and complex script references only when a
// corresponding face declaration exists in the styles part.
#[cold]
fn face(
    xml: &str,
    p: &super::Prefixes,
    index: &crate::metadata::defaults::Index,
    bindings: &super::xml::Bindings,
    font: &str,
    reserved: Option<&str>,
    insert: &mut String,
) -> String {
    // Only names starting with this family can collide. Check exact spellings,
    // including staged ones, without assuming a bound on numeric suffixes.
    let mut used = std::collections::HashSet::new();
    let mut found = None;
    index.visit_faces(xml, &mut |tag| {
        let face = bindings.face(tag);
        let Some(id) = face.face_name() else {
            return true;
        };
        if let Some(family) = face.font_family()
            && super::super::properties::scripts::unquote(&family) == font
        {
            found = Some(id.into_owned());
            return false;
        }
        if id.starts_with(font) {
            used.insert(id.into_owned());
        }
        true
    });
    if let Some(id) = found {
        return id;
    }
    let mut id = font.to_owned();
    let mut suffix = 0usize;
    while reserved == Some(id.as_str()) || used.contains(&id) {
        suffix += 1;
        id = format!("{font}-{suffix}");
    }
    p.tag(insert, "<", Ns::Style, "font-face", "");
    for ns in [Ns::Style, Ns::Svg] {
        if !bindings.binds(p.prefix(ns), ns) {
            let _ = write!(insert, r#" xmlns:{}="{}""#, p.prefix(ns), ns.uri());
        }
    }
    super::push_attribute(insert, p, Ns::Style, "name", &id);
    super::push_attribute(insert, p, Ns::Svg, "font-family", font);
    insert.push_str("/>");
    id
}

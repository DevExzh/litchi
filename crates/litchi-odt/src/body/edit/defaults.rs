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
        index: &crate::metadata::defaults::Index,
        update: &DefaultsUpdate,
    ) -> Result<()> {
        let p = held.prefixes.as_ref().unwrap_or(&body.tree.style_prefixes);
        update.text.validate()?;
        update.paragraph.validate()?;
        let mut paragraph = update.paragraph.attributes();
        let mut text_attrs = update.text.attributes();
        text_attrs.extend_from_slice(&update.slots);
        let mut declarations = String::new();
        if !self.styles.shared
            && let Some(scripts) = &update.text.scripts
        {
            let root = &body.tree.style_prefixes;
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
                        font,
                        previous.as_ref().map(|(_, id)| id.as_str()),
                        &mut declarations,
                    )?
                };
                previous = Some((font.as_str(), id.clone()));
                text_attrs.push((Ns::Style, key, id));
            }
        }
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
        if !declarations.is_empty() {
            if let Some(at) = index.declarations {
                let tag = opening(body.styles, at)?;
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

fn opening(xml: &str, at: usize) -> Result<&str> {
    let end = super::xml::tag_end(xml.as_bytes(), at)
        .ok_or_else(|| invalid("invalid font face declaration"))?;
    Ok(&xml[at..end])
}

// Word resolves the Asian and complex script references only when a
// corresponding face declaration exists in the styles part.
#[cold]
fn face(
    xml: &str,
    p: &super::Prefixes,
    index: &crate::metadata::defaults::Index,
    font: &str,
    reserved: Option<&str>,
    insert: &mut String,
) -> Result<String> {
    let catalog = index
        .declarations
        .map(|at| opening(xml, at))
        .transpose()?
        .unwrap_or_default();
    let mut suffix = 0;
    let mut reserve = |id: &str| {
        if id == font {
            suffix = suffix.max(1);
        } else if let Some(n) = id
            .strip_prefix(font)
            .and_then(|v| v.strip_prefix('-'))
            .and_then(|v| v.parse::<u32>().ok())
        {
            suffix = suffix.max(u64::from(n) + 1);
        }
    };
    if let Some(id) = reserved {
        reserve(id);
    }
    let mut found = None;
    index.visit_faces(xml, &mut |tag, catalog| {
        let Some(id) = super::xml::face_name(tag, catalog, p) else {
            return true;
        };
        if let Some(family) = super::xml::font_family(tag, catalog, p)
            && super::super::properties::scripts::unquote(&family) == font
        {
            found = Some(id.into_owned());
            return false;
        }
        reserve(&id);
        true
    });
    if let Some(id) = found {
        return Ok(id);
    }
    let id = if suffix == 0 {
        font.to_owned()
    } else {
        format!("{font}-{suffix}")
    };
    p.tag(insert, "<", Ns::Style, "font-face", "");
    for ns in [Ns::Style, Ns::Svg] {
        if !super::xml::face_binding(&format!("{}:", p.prefix(ns)), "", catalog, p, ns) {
            insert.push_str(&format!(r#" xmlns:{}="{}""#, p.prefix(ns), ns.uri()));
        }
    }
    super::push_attribute(insert, p, Ns::Style, "name", &id);
    super::push_attribute(insert, p, Ns::Svg, "font-family", font);
    insert.push_str("/>");
    Ok(id)
}

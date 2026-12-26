//! Resolve label fonts once per edited part, including symbol-font character sets.
use super::{Body, BodyEdits, Ns, Prefixes, Result, Splice, invalid, push_attribute, xml};
use crate::body::StylePart;

// Two newly created containers can share the insertion point immediately
// before the body. Font declarations always precede the styles that use them.
pub(super) fn insert(edits: &mut Vec<Splice>, style: Splice) {
    if style.range.is_empty()
        && let Some(last) = edits.last_mut()
        && last.range == style.range
    {
        last.bytes.push_str(&style.bytes);
    } else {
        edits.push(style);
    }
}

#[derive(Debug, Default)]
pub(super) struct Staged {
    families: xml::Faces,
    aliases: xml::Faces,
    order: Vec<String>,
}

impl BodyEdits {
    // A single identifier must work in both projections and must not
    // collide with another face reserved earlier in this edit.
    #[cold]
    #[inline(never)]
    pub(super) fn label_font(&mut self, body: Body<'_>, font: &str) -> Result<String> {
        let parts = body
            .list_parts()
            .ok_or_else(|| invalid("missing ODT list styles"))?;
        let staged = self.list_fonts.get_or_insert_default();
        if let Some(id) = xml::face_family(&staged.aliases, font) {
            return Ok(id.to_owned());
        }
        let maps = [
            parts.label_faces(StylePart::Automatic),
            parts.label_faces(StylePart::Common),
            &staged.families,
        ];
        let mut id = font.to_owned();
        let mut suffix = 0;
        while maps
            .iter()
            .any(|m| xml::face_family(m, &id).is_some_and(|v| v != font))
        {
            suffix += 1;
            id = format!("{font}-{suffix}");
        }
        if suffix > 0 {
            staged.aliases.insert(font.to_owned(), id.clone());
        }
        if xml::face_family(&staged.families, &id).is_none() {
            staged.families.insert(id.clone(), font.to_owned());
            staged.order.push(id.clone());
        }
        Ok(id)
    }

    #[inline(never)]
    pub(super) fn declare_list_fonts(&mut self, body: Body<'_>) -> Result<()> {
        let Some(staged) = self.list_fonts.as_deref() else {
            return Ok(());
        };
        let parts = body
            .list_parts()
            .ok_or_else(|| invalid("missing ODT list styles"))?;
        for (source, p, part, edits) in [
            (
                body.content,
                body.prefixes(),
                StylePart::Automatic,
                &mut self.flat_page,
            ),
            (
                body.styles,
                &body.tree.style_prefixes,
                StylePart::Common,
                &mut self.named_splices,
            ),
        ] {
            let present = parts.label_faces(part);
            let (at, header) =
                xml::style_container(source, p, "font-face-decls", xml::AFTER_FONTS, None)?;
            if self.styles.shared && header.is_none() {
                continue;
            }
            let mut out = String::new();
            for id in &staged.order {
                if xml::face_family(present, id).is_some() {
                    continue;
                }
                let name = xml::face_family(&staged.families, id).expect("reserved font");
                p.tag(&mut out, "<", Ns::Style, "font-face", "");
                for ns in [Ns::Style, Ns::Svg] {
                    if !p.is_bound(ns) || header.is_some_and(|h| h.contains("xmlns:")) {
                        push_attribute_ns(&mut out, p, ns);
                    }
                }
                push_attribute(&mut out, p, Ns::Style, "name", id);
                push_attribute(&mut out, p, Ns::Svg, "font-family", name);
                if xml::symbol_font(name) {
                    push_attribute(&mut out, p, Ns::Style, "font-charset", "x-symbol");
                }
                out.push_str("/>");
            }
            if out.is_empty() {
                continue;
            }
            if let Some(tag) = header {
                let open = if tag.ends_with("/>") {
                    super::compact_tag(tag, true)
                } else {
                    tag.to_owned()
                };
                super::page::replace(source, edits, tag, open, Some(out));
            } else {
                let o = p.prefix(Ns::Office);
                edits.push(Splice {
                    range: at..at,
                    bytes: format!("<{o}:font-face-decls>{out}</{o}:font-face-decls>"),
                    start_tag: false,
                });
            }
        }
        Ok(())
    }
}

fn push_attribute_ns(out: &mut String, p: &Prefixes, ns: Ns) {
    use std::fmt::Write;
    let _ = write!(out, " xmlns:{}=\"{}\"", p.prefix(ns), ns.uri());
}

//! Resolve label fonts once per edited part, including symbol-font character sets.
use super::{Body, BodyEdits, Ns, Prefixes, Result, Splice, layout, push_attribute, xml};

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

impl BodyEdits {
    pub(super) fn declare_list_fonts(&mut self, body: Body<'_>) -> Result<()> {
        if self.list_fonts.is_empty() {
            return Ok(());
        }
        let insert = |source: &str, p: &Prefixes, edits: &mut Vec<Splice>| {
            declarations(source, p, &self.list_fonts, self.styles.shared, edits)
        };
        insert(body.content, body.prefixes(), &mut self.flat_page)?;
        insert(
            body.styles,
            &body.tree.style_prefixes,
            &mut self.named_splices,
        )
    }
}

#[cold]
fn declarations(
    source: &str,
    p: &Prefixes,
    fonts: &[String],
    flat: bool,
    edits: &mut Vec<Splice>,
) -> Result<()> {
    let mut present = super::HashSet::new();
    let (at, header) = xml::style_container(
        source,
        p,
        "font-face-decls",
        xml::AFTER_FONTS,
        Some(&mut present),
    )?;
    if flat && header.is_none() {
        return Ok(());
    }
    let mut out = String::new();
    for name in fonts {
        if !present.insert(name.clone()) {
            continue;
        }
        let mut tag = String::new();
        p.tag(&mut tag, "<", Ns::Style, "font-face", "");
        push_attribute(&mut tag, p, Ns::Style, "name", name);
        push_attribute(&mut tag, p, Ns::Svg, "font-family", name);
        if [
            "Symbol",
            "Wingdings",
            "Wingdings 2",
            "Wingdings 3",
            "Webdings",
        ]
        .iter()
        .any(|f| name.eq_ignore_ascii_case(f))
        {
            push_attribute(&mut tag, p, Ns::Style, "font-charset", "x-symbol");
        }
        tag.push_str("/>");
        layout::bind(&mut tag, p, &[Ns::Style, Ns::Svg]);
        out.push_str(&tag);
    }
    if out.is_empty() {
        return Ok(());
    }
    let range = match header {
        Some(old) if old.ends_with("/>") => {
            out = format!("{}{out}{}", super::open_form(old), super::end_tag(old));
            at..at + old.len()
        },
        None => {
            let o = p.prefix(Ns::Office);
            out = format!("<{o}:font-face-decls>{out}</{o}:font-face-decls>");
            at..at
        },
        _ => at..at,
    };
    edits.push(Splice {
        range,
        bytes: out,
        start_tag: false,
    });
    Ok(())
}

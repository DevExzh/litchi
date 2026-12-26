//! Resolve label fonts once per edited part, including symbol-font character sets.
use super::{Body, BodyEdits, Ns, Prefixes, Result, Splice, invalid, layout, push_attribute, xml};
use quick_xml::{Reader, events::Event};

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
        self.list_fonts.sort_unstable();
        self.list_fonts.dedup();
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
    let mut reader = Reader::from_str(source);
    let offsets = crate::core::private::XmlOffsets::new(source);
    let mut present = vec![false; fonts.len()];
    let mut depth = 0usize;
    let mut header = None;
    let at = loop {
        let at = offsets.position(reader.buffer_position())?;
        let event = reader
            .read_event()
            .map_err(|_| invalid("invalid ODT font declarations"))?;
        match &event {
            Event::Start(tag) | Event::Empty(tag) => {
                let empty = matches!(event, Event::Empty(_));
                let end = offsets.position(reader.buffer_position())?;
                match (depth, p.resolve(tag.name().as_ref())) {
                    (1, Some((Ns::Office, b"font-face-decls"))) => {
                        header = Some(&source[at..end]);
                        if empty {
                            break at;
                        }
                    },
                    (
                        1,
                        Some((
                            Ns::Office,
                            b"styles" | b"automatic-styles" | b"master-styles" | b"body",
                        )),
                    ) => break at,
                    (2, Some((Ns::Style, b"font-face"))) if header.is_some() => {
                        if let Some(name) = xml::attribute(&source[at..end], p, Ns::Style, "name")
                            && let Ok(i) = fonts.binary_search_by(|s| s.as_str().cmp(&name))
                        {
                            present[i] = true;
                        }
                    },
                    _ => {},
                }
                if !empty {
                    depth += 1;
                }
            },
            Event::End(_) => {
                if depth == 2 && header.is_some() {
                    break at;
                }
                depth = depth.saturating_sub(1);
            },
            Event::Eof => return Err(invalid("missing ODT styles or body")),
            _ => {},
        }
    };
    if present.iter().all(|b| *b) || (flat && header.is_none()) {
        return Ok(());
    }
    let mut out = String::new();
    for (name, defined) in fonts.iter().zip(present) {
        if defined {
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
